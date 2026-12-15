using OfficeIMO.Pdf;

namespace OfficeIMO.TestAssets;

internal static class PdfEpubFixture {
    internal static byte[] Mixed(byte[] scan, bool secondScan = false) {
        using PdfDocument document = NewDocument(240, 180);
        document.Content.Paragraph(p => p.AddText("Native opening paragraph."))
            .Paragraph(p => p.AddBookmarkLink("See the scanned page", "scan"))
            .PageBreak().Bookmark("scan")
            .Canvas(canvas => canvas.Image(scan, Pt(65), Pt(10), Pt(110), Pt(160), alternativeText: "Scanned page"));
        if (secondScan)
            document.Content.PageBreak().Canvas(canvas => canvas.Image(scan, Pt(65), Pt(10), Pt(110), Pt(160), alternativeText: "Second scanned page"));
        return document.ToBytes();
    }

    internal static byte[] WithoutBookmarks() {
        using PdfDocument document = NewDocument(540, 720);
        document.Content.Canvas(canvas => {
            RunningContent(canvas, 1);
            Text(canvas, "Mapping the Coast", 74, 22, PdfStandardFont.HelveticaBold);
            Text(canvas, "The reconstruction team started at the harbor. Their reconstruc-", 133);
            Text(canvas, "tion kept the original shoreline in view.", 148);
            Text(canvas, "The log of the conversion ends with this conver-", 597);
        }).PageBreak().Canvas(canvas => {
            RunningContent(canvas, 2);
            Text(canvas, "sion of the last survey before winter.", 84);
            Text(canvas, "A long stretch of coast remained unsurveyed.", 149);
            Text(canvas, "Part did survive the winter.", 194);
            Text(canvas, "Chapter 3 describes the survey.", 239);
        }).PageBreak().Canvas(canvas => {
            RunningContent(canvas, 3);
            Text(canvas, "Chapter II: Soundings", 74);
            Text(canvas, "The second crew kept its own log\u00b9 and followed the deep channel.", 131);
            Text(canvas, "[1] The harbor archive preserves this log.", 601, 8);
        });
        return document.ToBytes();
    }

    private static PdfDocument NewDocument(int width, int height) {
        PdfDocument document = PdfDocument.Create(new PdfCreateOptions {
            PageSetup = { Size = new OfficePageSize(Pt(width), Pt(height)) },
            CreateOutlineFromHeadings = false,
            DefaultFont = PdfStandardFont.Helvetica
        });
        document.UpdateProperties(new PdfDocumentProperties { Title = "Field guide" });
        return document;
    }

    private static void RunningContent(PdfPageCanvas canvas, int page) {
        Text(canvas, "COAST SURVEY BULLETIN", 14, 8);
        Text(canvas, "Page " + page, 690, 8);
    }

    private static void Text(PdfPageCanvas canvas, string text, int top, int size = 12,
        PdfStandardFont font = PdfStandardFont.Helvetica) =>
        canvas.Text(text, Pt(46), Pt(top), Pt(470), Pt(28), Pt(size), font: font);

    private static OfficeLength Pt(int value) => OfficeLength.Points(value);
}
