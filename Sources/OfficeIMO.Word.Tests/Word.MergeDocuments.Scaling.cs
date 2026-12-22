using System.Diagnostics;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
#if WORD_PERFORMANCE_EVIDENCE
    [Trait("Category", "Performance")]
    [Trait("Category", "WordPerformanceEvidence")]
#endif
    [Fact]
    public void AppendDocument_ManyDocumentsWithPicturesAndHeadersKeepTheirParts() {
#if WORD_PERFORMANCE_EVIDENCE
        const int documentCount = 50;
        const int pictureCount = 50;
#else
        const int documentCount = 4;
        const int pictureCount = 3;
#endif
        byte[] picture = File.ReadAllBytes(Path.Combine(_directoryWithImages, "EvotecLogo.png"));
        byte[] source;
        using (WordDocument document = WordDocument.Create()) {
            document.AddParagraph("Source");
            document.PageSetup.Header.AddParagraph("Header");
            for (int index = 0; index < pictureCount; index++) {
                document.AddParagraph().AddImage(picture, OfficeLength.Pixels(16), OfficeLength.Pixels(16));
            }
            source = document.ToBytes();
        }

        using WordDocument destination = WordDocument.Create();
        destination.AddParagraph("Destination");
        // Each merge adds relationships to the destination's main part, so later merges look through more of them.
        var stopwatch = Stopwatch.StartNew();
        for (int index = 0; index < documentCount; index++) {
            using WordDocument next = WordDocument.Load(new MemoryStream(source));
            next.Paragraphs[0].Text = "Source " + index;
            next.PageSetup.Header.Paragraphs[0].Text = "Header " + index;
            destination.AppendDocument(next);
        }
        stopwatch.Stop();

        using WordDocument merged = WordDocument.Load(new MemoryStream(destination.ToBytes()));
        Assert.Equal(documentCount * pictureCount, merged.Images.Count);
        Assert.All(merged.Images, _ => Assert.Equal(picture, _.ToBytes()));
        Assert.Equal(
            new[] { "Destination" }.Concat(Enumerable.Range(0, documentCount).Select(_ => "Source " + _)),
            merged.Paragraphs.Select(_ => _.Text).Where(_ => _.Length != 0));
        Assert.Equal(documentCount + 1, merged.Sections.Count);
        for (int index = 0; index < documentCount; index++) {
            Assert.Equal("Header " + index, Assert.Single(merged.Sections[index + 1].PageSetup.Header.Paragraphs).Text);
        }
#if WORD_PERFORMANCE_EVIDENCE
        Assert.True(stopwatch.Elapsed < TimeSpan.FromSeconds(10), $"Merging took {stopwatch.Elapsed}.");
#endif
    }
}
