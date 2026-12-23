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
    public void Test_TocRefreshWithManyHeadingsKeepsItsLevelRange() {
#if WORD_PERFORMANCE_EVIDENCE
        const int headingCount = 6000;
#else
        const int headingCount = 40;
#endif
        WordParagraphStyle[] styles = { WordParagraphStyle.Heading1, WordParagraphStyle.Heading2, WordParagraphStyle.Heading3, WordParagraphStyle.Heading4 };
        using WordDocument document = WordDocument.Create();
        WordTableOfContents contents = document.AddTableOfContents();
        var expected = new List<(string Text, int Level)>();
        for (int index = 0; index < headingCount; index++) {
            int level = index % styles.Length + 1;
            string text = "Heading " + index;
            document.AddParagraph(text).Style = styles[level - 1];
            // The table lists levels 1 to 3, so every fourth heading is left out.
            if (level <= 3) expected.Add((text, level));
        }

        contents.Refresh();
        // The second refresh starts from a table that already lists every included heading.
        var stopwatch = Stopwatch.StartNew();
        WordTableOfContentsRefreshReport report = contents.Refresh();
        stopwatch.Stop();

        Assert.Equal(expected, report.Entries.Select(_ => (_.Text, _.Level)));
        Assert.Equal(headingCount - expected.Count, report.SkippedHeadingCount);
        Assert.Equal(1, contents.MinLevel);
        Assert.Equal(3, contents.MaxLevel);
#if WORD_PERFORMANCE_EVIDENCE
        Assert.True(stopwatch.Elapsed < TimeSpan.FromSeconds(10), $"Refreshing took {stopwatch.Elapsed}.");
#endif
    }
}
