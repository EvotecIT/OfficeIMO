using System.Text;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public class PdfBookmarkEditorTests {
    [Fact]
    public void Edit_AddsRenamesMovesNestsRetargetsRemovesAndRebuilds() {
        // The reading fixture keeps the built-in heading metrics; the reader's level heuristics are not what this test covers.
        byte[] source = PdfDocument.Create(new PdfCreateOptions { CreateOutlineFromHeadings = true, DefaultHeadingStyles = new PdfHeadingStyles() })
            .H1("First")
            .Paragraph(p => p.AddText("Page one"))
            .PageBreak()
            .H1("Second")
            .H2("Detail")
            .Paragraph(p => p.AddText("Page two"))
            .ToBytes();
        var readOptions = new PdfLoadOptions { Limits = new PdfReadLimits { MaxJavaScripts = PdfReadLimits.DefaultMaxJavaScripts + 17 } };

        PdfBookmarkEditResult edited = PdfDocument.Load(source, readOptions).Bookmarks.Edit(session => {
            PdfBookmarkNode first = session.Roots[0];
            PdfBookmarkNode second = session.Roots[1];
            session.Rename(first.Id, "Renamed first");
            PdfBookmarkNode added = session.Add("Added", 1, destinationTop: 500);
            session.Move(added.Id, second.Id, 0);
            session.Retarget(second.Id, 1, 400);
            session.Remove(second.Children.Last().Id);
        });

        Assert.Equal(PdfMutationExecutionMode.FullRewrite, edited.MutationPlan.ExecutionMode);
        Assert.Equal("Renamed first", edited.Bookmarks[0].Title);
        Assert.Equal(1, edited.Bookmarks[1].PageNumber);
        Assert.Equal("Added", Assert.Single(edited.Bookmarks[1].Children).Title);
        Assert.Empty(edited.ToDocument().Bookmarks.Validate());
        Assert.Equal(PdfReadLimits.DefaultMaxJavaScripts + 17, edited.ToDocument().ReadOptions.Limits.MaxJavaScripts);

        PdfBookmarkEditResult rebuilt = edited.ToDocument().Bookmarks.Edit(session => session.RebuildFromHeadings());
        Assert.Contains(rebuilt.Bookmarks, static outline => outline.Title == "First");
        Assert.Contains(rebuilt.Bookmarks, static outline => outline.Title == "Second");
        Assert.Contains(rebuilt.Bookmarks.SelectMany(static outline => outline.Children), static outline => outline.Title == "Detail");
    }

    [Fact]
    public void Edit_PreservesDestinationModesCoordinatesAndZoom() {
        byte[] source = BuildDestinationModesPdf();

        PdfBookmarkEditResult edited = PdfBookmarkEditor.Edit(source, session => session.Rename(session.Roots[0].Id, "Renamed FitH"));

        Assert.Equal(2, edited.Bookmarks.Count);
        PdfBookmarkItem fitHorizontal = edited.Bookmarks[0];
        Assert.Equal("Renamed FitH", fitHorizontal.Title);
        Assert.Equal(PdfOpenActionDestinationMode.FitHorizontal, fitHorizontal.DestinationMode);
        Assert.Equal(144d, fitHorizontal.DestinationTop);
        PdfBookmarkItem xyz = edited.Bookmarks[1];
        Assert.Equal(PdfOpenActionDestinationMode.Xyz, xyz.DestinationMode);
        Assert.Equal(12d, xyz.DestinationLeft);
        Assert.Equal(100d, xyz.DestinationTop);
        Assert.Equal(1.5d, xyz.DestinationZoom);
    }

    [Fact]
    public void ARefusedMoveOrAddLeavesTheBookmarksAsTheyWere() {
        PdfBookmarkEditResult edited = PdfBookmarkEditor.Edit(BuildDestinationModesPdf(), session => {
            string first = session.Roots[0].Id;
            Assert.Throws<KeyNotFoundException>(() => session.Move(first, "missing"));
            Assert.Throws<ArgumentOutOfRangeException>(() => session.Move(first, index: 2));
            // The id the new bookmark would get is no parent yet.
            Assert.Throws<KeyNotFoundException>(() => session.Add("New", 1, "bookmark-3"));
            session.Move(session.Roots[1].Id, first);
        });

        PdfBookmarkItem root = Assert.Single(edited.Bookmarks);
        Assert.Equal("Fit horizontal", root.Title);
        Assert.Equal("XYZ", Assert.Single(root.Children).Title);
    }

    [Fact]
    public void EditAndMerge_KeepThousandsOfBookmarksAndDeepLevels() {
        // Each of the 5,000 top-level bookmarks has a child; the last child starts a chain 200 levels deep.
        byte[] source = BuildLargeOutlinePdf(roots: 5_000, depth: 200);
        Assert.Equal(10_198, Count(PdfReadDocument.Open(source).Bookmarks));

        PdfBookmarkEditResult edited = PdfDocument.Load(source).Bookmarks.Edit(session => session.Rename(session.Roots[0].Id, "Renamed"));

        Assert.Equal(10_198, Count(PdfReadDocument.Open(edited.ToBytes()).Bookmarks));
        var merged = PdfMerger.MergeResult(
            new PdfMergeOptions { Policy = new PdfMergePolicy { Outlines = PdfMergeStructureMode.Combine } }, source, source);
        Assert.Equal(20_396, Count(PdfReadDocument.Open(merged.ToBytes()).Bookmarks));
    }

    [Fact]
    public void EditAndMerge_RefuseAnOutlineThatWasNotReadCompletely() {
        byte[] source = BuildLargeOutlinePdf(roots: 1, depth: 300);

        Assert.Throws<InvalidOperationException>(() => PdfDocument.Load(source).Bookmarks.Edit(session => session.Rename(session.Roots[0].Id, "Renamed")));
        Assert.Throws<PdfMutationBlockedException>(() => PdfMerger.MergeResult(
            new PdfMergeOptions { Policy = new PdfMergePolicy { Outlines = PdfMergeStructureMode.Combine } }, source, source));
    }

    private static int Count(IReadOnlyList<PdfBookmarkItem> bookmarks) => bookmarks.Sum(static bookmark => 1 + Count(bookmark.Children));

    private static byte[] BuildLargeOutlinePdf(int roots, int depth) {
        var pdf = new StringBuilder("%PDF-1.7\n1 0 obj\n<< /Type /Catalog /Pages 2 0 R /Outlines 4 0 R >>\nendobj\n" +
            "2 0 obj\n<< /Type /Pages /Count 1 /Kids [3 0 R] >>\nendobj\n" +
            "3 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 200 200] >>\nendobj\n" +
            "4 0 obj\n<< /Type /Outlines /First 5 0 R /Last " + (roots * 2 + 3) + " 0 R >>\nendobj\n");
        int next = 5 + roots * 2;
        for (int root = 0; root < roots; root++) {
            int number = 5 + root * 2;
            bool last = root == roots - 1;
            Add(number, 4, number + 1, last ? 0 : number + 2);
            Add(number + 1, number, last && depth > 2 ? next : 0, 0);
        }
        for (int level = 3; level <= depth; level++, next++) Add(next, next - 1, level < depth ? next + 1 : 0, 0);
        pdf.Append("trailer\n<< /Root 1 0 R /Size ").Append(next).Append(" >>\n%%EOF\n");
        return Encoding.ASCII.GetBytes(pdf.ToString());

        void Add(int number, int parent, int first, int sibling) {
            pdf.Append(number).Append(" 0 obj\n<< /Title (Item ").Append(number).Append(") /Parent ").Append(parent).Append(" 0 R /Dest [3 0 R /Fit]");
            if (first > 0) pdf.Append(" /First ").Append(first).Append(" 0 R /Last ").Append(first).Append(" 0 R");
            if (sibling > 0) pdf.Append(" /Next ").Append(sibling).Append(" 0 R");
            pdf.Append(" >>\nendobj\n");
        }
    }

    private static byte[] BuildDestinationModesPdf() {
        string pdf = string.Join("\n", new[] {
            "%PDF-1.7",
            "1 0 obj", "<< /Type /Catalog /Pages 2 0 R /Outlines 5 0 R /PageMode /UseOutlines >>", "endobj",
            "2 0 obj", "<< /Type /Pages /Count 1 /Kids [3 0 R] >>", "endobj",
            "3 0 obj", "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 200 200] /Contents 4 0 R >>", "endobj",
            "4 0 obj", "<< /Length 0 >>", "stream", string.Empty, "endstream", "endobj",
            "5 0 obj", "<< /Type /Outlines /First 6 0 R /Last 7 0 R /Count 2 >>", "endobj",
            "6 0 obj", "<< /Title (Fit horizontal) /Parent 5 0 R /Dest [3 0 R /FitH 144] /Next 7 0 R >>", "endobj",
            "7 0 obj", "<< /Title (XYZ) /Parent 5 0 R /Dest [3 0 R /XYZ 12 100 1.5] /Prev 6 0 R >>", "endobj",
            "trailer", "<< /Root 1 0 R /Size 8 >>", "%%EOF"
        }) + "\n";
        return Encoding.ASCII.GetBytes(pdf);
    }
}
