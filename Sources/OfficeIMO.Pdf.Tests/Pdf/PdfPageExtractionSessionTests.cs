using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public sealed class PdfPageExtractionSessionTests {
    [Fact]
    public void ReadModelEditsDoNotChangeMetadataPreservedByPageOperations() {
        byte[] bytes = PdfDocument.Create().WithInfo(title: "Original title")
            .Paragraph(p => p.AddText("FirstPage")).PageBreak().Paragraph(p => p.AddText("SecondPage")).ToBytes();
        PdfDocument source = PdfDocument.Load(bytes);
        source.Read().Properties.Title = "Changed read model";
        source.Inspect().Properties.Author = "Changed inspection";

        var outputs = new List<PdfDocument> { source.Pages.Extract(OfficePageSelector.From(1)), PdfDocument.Merge(new[] { source, source }) };
        outputs.AddRange(source.Pages.Split());
        outputs.AddRange(source.Pages.Split(new[] { OfficePageSelector.From(2), OfficePageSelector.From(1) }));
        foreach (PdfDocument output in outputs) {
            PdfDocumentProperties metadata = PdfReadDocument.Open(output.ToBytes()).Metadata;
            Assert.Equal("Original title", metadata.Title);
            Assert.Null(metadata.Author);
        }
        Assert.Equal(bytes, source.ToBytes());
    }

    [Fact]
    public void HeaderAfterLeadingBytesStillAllowsPageOperations() {
        byte[] pdf = PdfDocument.Create().Paragraph(p => p.AddText("OffsetHeader")).ToBytes();
        byte[] shifted = System.Text.Encoding.ASCII.GetBytes("# PDF processors must accept data before the header\r\n")
            .Concat(pdf).ToArray();
        PdfDocument source = PdfDocument.Load(shifted);

        Assert.Equal(PdfSyntax.GetHeaderVersion(pdf), source.Preflight().Probe.HeaderVersion);
        Assert.Contains("OffsetHeader", source.Pages.Extract(OfficePageSelector.From(1)).Reader.Text());
    }

    [Fact]
    public void CompoundSelectionsPreserveRepeatedPagesOrderAndSource() {
        byte[] bytes = PdfDocument.Create().Paragraph(p => p.AddText("FirstPage"))
            .PageBreak().Paragraph(p => p.AddText("SecondPage"))
            .PageBreak().Paragraph(p => p.AddText("ThirdPage")).ToBytes();
        PdfDocument source = PdfDocument.Load(bytes);
        _ = source.Read();
        IReadOnlyList<PdfDocument> parts = source.Pages.Split(new[] {
            OfficePageSelector.From(3, 1), OfficePageSelector.From(2, 2), OfficePageSelector.From(1, 2, 3) });
        string[][] expected = { new[] { "ThirdPage", "FirstPage" }, new[] { "SecondPage", "SecondPage" },
            new[] { "FirstPage", "SecondPage", "ThirdPage" } };
        Assert.Equal(expected.Length, parts.Count);
        for (int index = 0; index < parts.Count; index++) {
            using var independent = UglyToad.PdfPig.PdfDocument.Open(parts[index].ToBytes());
            Assert.Equal(expected[index], independent.GetPages().Select(static page => page.Text.Trim()).ToArray());
            Assert.Equal(expected[index].Length, parts[index].Inspect().PageCount);
        }
        Assert.Equal(bytes, source.ToBytes());
        Assert.Equal(3, source.Inspect().PageCount);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void EachPartIsTheSameAsAnExtractionFromAFreshDocument(bool tagged) {
        byte[] bytes = tagged ? PdfTaggedPageOrganizationTests.CreateTaggedSource() : PdfDocument.Create()
            .H1("First chapter").TextField("Name", value: "Ada").PageBreak()
            .H1("Second chapter").TextField("City", value: "London").PageBreak()
            .H1("Third chapter").ToBytes();
        PdfDocument source = PdfDocument.Load(bytes);
        string text = source.Reader.Text();

        byte[][] parts = source.Pages.Split().Select(static part => part.ToBytes()).ToArray();
        byte[][] again = source.Pages.Split().Select(static part => part.ToBytes()).ToArray();

        Assert.Equal(tagged ? 2 : 3, parts.Length);
        for (int index = 0; index < parts.Length; index++) {
            byte[] fresh = PdfDocument.Load(bytes).Pages.Extract(OfficePageSelector.From(index + 1)).ToBytes();
            Assert.Equal(fresh, parts[index]);
            Assert.Equal(fresh, again[index]);
        }
        Assert.Equal(text, source.Reader.Text());
        Assert.Equal(bytes, source.ToBytes());
    }

    // A signature marker is found wherever it falls in the blocks that the security scan reads at once.
    [Fact]
    public void NameSearchFindsEveryUpperCaseNameStart() {
        for (int length = 0; length <= 200; length++) {
            for (int position = 0; position < length; position++) {
                var bytes = new byte[length];
                bytes[position] = (byte)'/';
                if (position > 0) bytes[position - 1] = (byte)'/';
                if (position + 1 < length) bytes[position + 1] = (byte)'S';
                Assert.Equal(position + 1 < length ? position : -1, PdfByteSearch.IndexOfUpperCaseName(bytes, 0, length));
            }
        }

        // Several names can share a block, and the scan stops for cancellation at ends that fall anywhere.
        var names = new byte[1000];
        var expected = new List<int>();
        for (int position = 0; position + 1 < names.Length; position += 2 + position * 7 % 45) {
            names[position] = (byte)'/';
            names[position + 1] = (byte)(position % 3 == 0 ? 's' : 'S');
            if (position % 3 != 0) expected.Add(position);
        }
        foreach (int step in new[] { 1, 63, 64, 65, 1000 }) {
            var found = new List<int>();
            var search = new PdfByteSearch.UpperCaseNames(names);
            for (int end = Math.Min(step, names.Length); ; end = Math.Min(end + step, names.Length)) {
                for (int next = search.Next(end); next >= 0; next = search.Next(end)) {
                    Assert.True(next < end);
                    found.Add(next);
                }
                if (end == names.Length) break;
            }
            Assert.Equal(expected, found);
        }
    }

    [Fact]
    public void ChainedSelectionsKeepPageOrderAndValidatedPipelineCounts() {
        byte[] bytes = PdfDocument.Create().Paragraph(p => p.AddText("FirstPage"))
            .PageBreak().Paragraph(p => p.AddText("SecondPage"))
            .PageBreak().Paragraph(p => p.AddText("ThirdPage")).ToBytes();
        PdfDocument source = PdfDocument.Load(bytes);

        PdfDocument first = source.Pages.Extract(OfficePageSelector.Parse("3,1-2"));
        PdfDocument second = first.Pages.Extract(OfficePageSelector.From(2, 1));

        Assert.Equal(3, first.Pipeline.Output?.PageCount);
        Assert.Equal(2, second.Pipeline.Output?.PageCount);
        using var independent = UglyToad.PdfPig.PdfDocument.Open(second.ToBytes());
        Assert.Equal(new[] { "FirstPage", "ThirdPage" },
            independent.GetPages().Select(static page => page.Text.Trim()).ToArray());
        Assert.Equal(bytes, source.ToBytes());
    }

    [Fact]
    public void WarmSourceStillEnforcesExplicitParserLimitsForPageOperations() {
        byte[] bytes = PdfDocument.Create().Paragraph(p => p.AddText("Readable")).ToBytes();
        PdfDocument source = PdfDocument.Load(bytes);
        Assert.Contains("Readable", source.Reader.Text());
        PdfLoadOptions restricted = new PdfLoadOptions { Limits = new PdfReadLimits { MaxIndirectObjects = 1 } };
        AssertBlocked(source.Pages.ExtractResult(OfficePageSelector.From(1), restricted),
            PdfReadBlockerKind.ParserUnsupported, "maximum 1");
        AssertBlocked(source.Pages.SplitResult(options: restricted),
            PdfReadBlockerKind.ParserUnsupported, "maximum 1");
        Assert.Equal(bytes, source.ToBytes());
        Assert.Contains("Readable", source.Pages.Extract(OfficePageSelector.From(1)).Reader.Text());
    }

    [Fact]
    public void WarmEncryptedSourceDoesNotBypassAnOverridePassword() {
        byte[] bytes = PdfDocument.Create(new PdfCreateOptions().Encryption("open", "owner"))
            .Paragraph(p => p.AddText("SecretPage")).ToBytes();
        PdfDocument source = PdfDocument.Load(bytes, new PdfLoadOptions { Password = "owner" });
        Assert.Contains("SecretPage", source.Reader.Text());
        PdfLoadOptions incorrect = new PdfLoadOptions { Password = "incorrect" };
        AssertBlocked(source.Pages.ExtractResult(OfficePageSelector.From(1), incorrect),
            PdfReadBlockerKind.Encryption, "password is invalid");
        AssertBlocked(source.Pages.SplitResult(options: incorrect),
            PdfReadBlockerKind.Encryption, "password is invalid");
        Assert.Equal(bytes, source.ToBytes());
        Assert.Contains("SecretPage", source.Pages.Extract(OfficePageSelector.From(1)).Reader.Text());
    }

    private static void AssertBlocked<T>(PdfOperationResult<T> result, PdfReadBlockerKind blocker, string diagnostic)
        where T : class {
        Assert.False(result.CanAttempt);
        Assert.False(result.Succeeded);
        Assert.Null(result.Value);
        Assert.Null(result.Exception);
        Assert.True(result.Preflight.HasReadBlocker(blocker));
        Assert.Contains(result.Diagnostics, message => message.IndexOf(diagnostic, StringComparison.Ordinal) >= 0);
    }
}
