using System.Collections;
using OfficeIMO.Pdf;
using OfficeIMO.Reader;
using OfficeIMO.Reader.Pdf;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class ReaderPageGroupingScalingTests {
    private const int PageCount = 60;

    [Fact]
    public void PdfPagesTakeTheirContentFromOneReadOfTheDocument() {
        var pdf = PdfDocument.Create();
        for (int page = 1; page <= PageCount; page++) {
            if (page > 1) pdf.PageBreak();
            pdf.Paragraph(static paragraph => paragraph.AddText("Text"));
        }
        PdfDocumentReadResult document = PdfDocument.Load(pdf.ToBytes()).Read();
        Assert.Equal(PageCount, document.Pages.Count);
        CountedList<OfficeDocumentBlock> blocks = Items(static location => new OfficeDocumentBlock { Location = location });
        CountedList<OfficeDocumentOcrCandidate> candidates = Items(static location => new OfficeDocumentOcrCandidate { Location = location });

        IReadOnlyList<OfficeDocumentPage> pages = Build(CancellationToken.None);

        Assert.All(pages, static (page, index) => {
            Assert.Equal(index, Assert.Single(page.Blocks).Location.SourceBlockIndex);
            Assert.Equal(index, Assert.Single(page.OcrCandidates).Location.SourceBlockIndex);
        });
        Assert.InRange(blocks.Reads, PageCount, PageCount * 2);
        Assert.InRange(candidates.Reads, PageCount, PageCount * 2);

        // A cancellation takes effect while the content is grouped, not after it.
        using var cancellation = new CancellationTokenSource();
        blocks.Reads = 0;
        blocks.OnRead = cancellation.Cancel;
        Assert.Throws<OperationCanceledException>(() => Build(cancellation.Token));
        Assert.InRange(blocks.Reads, 1, 2);

        IReadOnlyList<OfficeDocumentPage> Build(CancellationToken token) => PdfReaderAdapter.BuildDocumentPages(document.Pages,
            new PdfReaderAdapter.SourceMetadata(ReaderSource.FromName("document.pdf", "document.pdf", new ReaderOptions())), blocks,
            Array.Empty<ReaderTable>(), Array.Empty<OfficeDocumentAsset>(), Array.Empty<OfficeDocumentLink>(), Array.Empty<OfficeDocumentFormField>(), candidates, token);
    }

    [Fact]
    public void RecognizedPagesTakeTheirContentFromOneReadOfTheDocument() {
        CountedList<OfficeDocumentBlock> blocks = Items(static location => new OfficeDocumentBlock { Location = location });
        CountedList<OfficeDocumentOcrCandidate> candidates = Items(static location => new OfficeDocumentOcrCandidate { Location = location });
        OfficeDocumentPage[] source = Items(static location => new OfficeDocumentPage { Location = location }).ToArray();

        IReadOnlyList<OfficeDocumentPage> pages = OfficeDocumentOcrEnrichmentExtensions.BuildPages(ReaderInputKind.Pdf, source, blocks,
            new Dictionary<OfficeDocumentBlock, IReadOnlyList<OfficeDocumentBlock>>(), candidates, new HashSet<string?>());

        Assert.All(pages, static (page, index) => {
            Assert.Equal(index, Assert.Single(page.Blocks).Location.SourceBlockIndex);
            Assert.Equal(index, Assert.Single(page.OcrCandidates).Location.SourceBlockIndex);
        });
        Assert.InRange(blocks.Reads, PageCount, PageCount * 2);
        Assert.InRange(candidates.Reads, PageCount, PageCount * 2);
    }

    private static CountedList<T> Items<T>(Func<ReaderLocation, T> create) => new(Enumerable.Range(0, PageCount)
        .Select(index => create(new ReaderLocation { Path = "document.pdf", PageNumber = index + 1, SourceBlockIndex = index })).ToArray());

    private sealed class CountedList<T>(T[] items) : IReadOnlyList<T> {
        internal int Reads;
        internal Action? OnRead;
        public int Count => items.Length;
        public T this[int index] { get { Reads++; OnRead?.Invoke(); return items[index]; } }
        public IEnumerator<T> GetEnumerator() { for (int index = 0; index < Count; index++) yield return this[index]; }
        IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();
    }
}
