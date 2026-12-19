using System.Text;
using OfficeIMO.ContentSafety;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

/// <summary>What opening an existing PDF promises: a readable document or an exception, and a way back to its source.</summary>
public sealed class PdfDocumentLoadContractTests {
    [Fact]
    public async Task TruncatedInputEitherRecoversAPageOrFailsToLoad() {
        byte[] source = TwoPages();
        int recovered = 0;
        for (int length = 0; length < source.Length; length += 97) {
            byte[] cut = source.Take(length).ToArray();
            PdfDocument document;
            try {
                document = PdfDocument.Load(cut);
            } catch (OfficeInvalidFileException) {
                await Assert.ThrowsAsync<OfficeInvalidFileException>(() => PdfDocument.LoadAsync(new MemoryStream(cut)));
                Assert.Throws<OfficeInvalidFileException>(() => PdfDocument.Load(new MemoryStream(cut), new PdfLoadOptions { InputMode = PdfInputMode.Seekable }));
                continue;
            }

            recovered++;
            Assert.True(document.Pages.Count > 0, "Loaded without a page at " + length + " bytes.");
        }
        Assert.True(recovered > 0);
    }

    [Fact]
    public void RecoveredInputReportsItsRepairsAtLoad() {
        byte[] source = TwoPages();
        byte[] cut = source.Take(source.Length - 40).ToArray();
        OfficeConversionReport? intact = null, repaired = null;

        PdfDocument.Load(source, new PdfLoadOptions { OnReport = report => intact = report });
        PdfDocument document = PdfDocument.Load(cut, new PdfLoadOptions { OnReport = report => repaired = report });

        Assert.Empty(intact!.Diagnostics);
        Assert.NotEmpty(repaired!.Diagnostics);
        Assert.Equal(document.RepairReport.Diagnostics.Select(item => item.Code), repaired.Diagnostics.Select(item => item.Code));
    }

    [Fact]
    public void AnIntactPdfWithoutPagesLoads() {
        byte[] source = Encoding.ASCII.GetBytes(
            "%PDF-1.7\n1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj\n" +
            "2 0 obj\n<< /Type /Pages /Count 0 /Kids [] >>\nendobj\n" +
            "trailer\n<< /Root 1 0 R /Size 3 >>\n%%EOF\n");

        Assert.Equal(0, PdfDocument.Load(source).Pages.Count);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task SaveReplacesTheContentsOfAWritableSourceStream(bool asynchronous) {
        using var stream = new MemoryStream();
        stream.Write(TwoPages());
        stream.Write(new byte[4096]); // Content past the saved PDF must not survive.
        stream.Position = 0;
        PdfDocument document = asynchronous ? await PdfDocument.LoadAsync(stream) : PdfDocument.Load(stream);
        document.Pages.Remove(OfficePageSelector.From(1));

        if (asynchronous) await document.SaveAsync(); else document.Save();

        document.Dispose();
        Assert.True(stream.CanWrite);
        Assert.Equal(document.ToBytes(), stream.ToArray());
        Assert.Single(PdfDocument.Load(stream.ToArray()).Pages);
    }

    [Fact]
    public void ASourceThatCannotBeReplacedIsOnlyRead() {
        byte[] source = TwoPages();
        using var readOnly = new MemoryStream(source, writable: false);
        using var writable = new MemoryStream();
        writable.Write(source);

        Assert.Throws<InvalidOperationException>(() => PdfDocument.Load(readOnly).Save());
        using PdfDocument inPlace = PdfDocument.Load(Rewound(writable), new PdfLoadOptions { InputMode = PdfInputMode.Seekable });
        Assert.Throws<InvalidOperationException>(() => inPlace.Save());
        Assert.Equal(source, writable.ToArray());
    }

    [Fact]
    public void ContentCleanupEditsTheLoadedDocument() {
        PdfDocument document = PdfDocument.Load(PdfDocument.Create().Paragraph(text => text.AddText("Visible")).Paragraph(text => text.AddText("Concealed").Color(OfficeColor.White)).ToBytes());
        byte[] original = document.ToBytes();
        OfficeContentSafetyFinding concealed = document.InspectContentSafety().Findings.First(item => item.TextPreview.Contains("Concealed"));

        Assert.False(document.RemoveSelectedContent(new OfficeContentCleanupSelection(Array.Empty<string>())).Changes.Any());
        Assert.Equal(original, document.ToBytes());
        OfficeContentCleanupResult result = document.RemoveSelectedContent(new OfficeContentCleanupSelection(new[] { concealed.Id }));

        Assert.Equal(result.Output, document.ToBytes());
        Assert.DoesNotContain("Concealed", document.ExtractText());
        Assert.Contains("Visible", document.ExtractText());
    }

    private static MemoryStream Rewound(MemoryStream stream) { stream.Position = 0; return stream; }

    private static byte[] TwoPages() => PdfDocument.Create(document => {
        document.Page(page => page.Content(content => content.Paragraph(text => text.AddText("First"))));
        document.Page(page => page.Content(content => content.Paragraph(text => text.AddText("Second"))));
    }).ToBytes();
}
