using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public class PdfRunSetTests {
    [Fact]
    public void RunSetAndMapMatchReferenceIdentityForScatteredRuns() {
        // Runs numbered close together, far apart and out of order, so the index widens in both directions and
        // spills numbers it cannot cover cheaply into its overflow.
        var runs = new List<PdfTextSpan>();
        for (int group = 0; group < 6; group++) {
            for (int index = 0; index < 40; index++) runs.Add(new PdfTextSpan("r", "F1", 10, index, group));
            for (int gap = 0; gap < 20_000; gap++) _ = new PdfTextSpan("gap", "F1", 10, 0, 0);
        }
        var random = new Random(7);
        PdfTextSpan[] added = runs.OrderBy(_ => random.Next()).Where((_, index) => index % 3 != 0).ToArray();

        var set = new PdfRunSet();
        var map = new PdfRunMap<int>();
        var expected = new HashSet<PdfTextSpan>();
        for (int index = 0; index < added.Length; index++) {
            Assert.Equal(expected.Add(added[index]), set.Add(added[index]));
            Assert.False(set.Add(added[index]));
            map.Set(added[index], index);
        }

        Assert.Equal(expected.Count, set.Count);
        for (int index = 0; index < runs.Count; index++) {
            PdfTextSpan run = runs[index];
            Assert.Equal(expected.Contains(run), set.Contains(run));
            Assert.Equal(expected.Contains(run), map.TryGetValue(run, out int value));
            if (expected.Contains(run)) Assert.Same(run, added[value]);
        }
        // A clone is a different run even though it copies every field of its source.
        Assert.False(set.Contains(runs[0].WithCanRestamp(false)));
    }
}
