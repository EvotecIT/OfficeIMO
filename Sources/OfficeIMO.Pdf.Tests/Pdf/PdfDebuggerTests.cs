using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public class PdfDebuggerTests {
    [Fact]
    public void Dump_ProjectsObjectsRevisionsResourcesOperatorsAndReachability() {
        byte[] source = PdfDocument.Create()
            .WithInfo(title: "Debugger original")
            .Paragraph(paragraph => paragraph.AddText("Debugger body"))
            .ToBytes();
        byte[] updated = PdfIncrementalUpdater.UpdateMetadata(source, title: "Debugger updated");

        PdfDebuggerReport report = PdfDocument.Load(updated).Debug(new PdfDebuggerOptions {
            IncludeDecodedStreamPreviews = true
        });
        PdfDebugPage page = Assert.Single(report.Pages);
        string text = report.ToText();

        Assert.True(report.Objects.Count >= 6);
        Assert.True(report.Revisions.Count >= 2);
        Assert.Contains(report.Objects, item => item.Kind == "Dictionary.Catalog" && item.Reachable);
        Assert.Contains(report.Objects, item => !item.Reachable);
        Assert.Contains("Font", page.ResourceCategories);
        Assert.NotEmpty(page.ContentObjectNumbers);
        Assert.Contains("BT", page.ContentOperators);
        Assert.Contains("Tf", page.ContentOperators);
        Assert.Contains(page.ContentOperators, name => name is "Tj" or "TJ");
        Assert.Contains("ET", page.ContentOperators);
        Assert.False(page.ContentOperatorsTruncated);
        Assert.Contains(report.Objects, item => item.DecodedStreamPreview?.Contains("BT", StringComparison.Ordinal) == true);
        Assert.Contains("PDF DEBUG DUMP", text, StringComparison.Ordinal);
        Assert.Contains("REV 2", text, StringComparison.Ordinal);
        Assert.Contains("PAGE 1", text, StringComparison.Ordinal);
        Assert.Contains("operators=[", text, StringComparison.Ordinal);
    }

    [Fact]
    public void Dump_BoundsOperatorsAndReadsEncryptedDocumentsWithExplicitOptions() {
        byte[] encrypted = PdfDocument.Create(new PdfCreateOptions().Encryption("open", "owner"))
            .Paragraph(paragraph => paragraph.AddText("Encrypted debugger"))
            .ToBytes();

        PdfDebuggerReport report = PdfDebugger.Dump(
            encrypted,
            new PdfDebuggerOptions { MaxContentOperatorsPerPage = 2 },
            new PdfLoadOptions { Password = "open" });

        PdfDebugPage page = Assert.Single(report.Pages);
        Assert.Equal(2, page.ContentOperators.Count);
        Assert.True(page.ContentOperatorsTruncated);
        Assert.Equal(OfficePasswordFailureReason.Required, Assert.Throws<OfficePasswordException>(() => PdfDebugger.Dump(encrypted)).Reason);
        Assert.Throws<ArgumentOutOfRangeException>(() => PdfDebugger.Dump(encrypted, new PdfDebuggerOptions { MaxContentOperatorsPerPage = 0 }, new PdfLoadOptions { Password = "open" }));
    }

    [Fact]
    public void Dump_PathAndStreamEnforceParserInputBudgetBeforeBuffering() {
        byte[] source = PdfDocument.Create().Paragraph(paragraph => paragraph.AddText("Bounded debugger")).ToBytes();
        var readOptions = new PdfLoadOptions {
            Limits = new PdfReadLimits { MaxInputBytes = source.Length - 1L }
        };

        using var stream = new MemoryStream(source);
        OfficeLimitExceededException streamException = Assert.Throws<OfficeLimitExceededException>(() =>
            PdfDebugger.Dump(stream, readOptions: readOptions));
        Assert.Equal(nameof(PdfLoadOptions.MaxInputBytes), streamException.LimitName);

        string path = Path.Combine(Path.GetTempPath(), "OfficeIMO.Pdf.Debugger." + Guid.NewGuid().ToString("N") + ".pdf");
        try {
            File.WriteAllBytes(path, source);
            OfficeLimitExceededException pathException = Assert.Throws<OfficeLimitExceededException>(() =>
                PdfDebugger.Dump(path, readOptions: readOptions));
            Assert.Equal(nameof(PdfLoadOptions.MaxInputBytes), pathException.LimitName);
        } finally {
            if (File.Exists(path)) File.Delete(path);
        }
    }

    [Fact]
    public void Dump_StreamReadsFromCurrentPosition() {
        byte[] source = PdfDocument.Create()
            .Paragraph(paragraph => paragraph.AddText("Current-position debugger"))
            .ToBytes();
        byte[] prefixed = new byte[source.Length + 5];
        for (int index = 0; index < 5; index++) {
            prefixed[index] = 0xFF;
        }
        Buffer.BlockCopy(source, 0, prefixed, 5, source.Length);

        using var stream = new MemoryStream(prefixed);
        stream.Position = 5;

        PdfDebuggerReport report = PdfDebugger.Dump(
            stream,
            readOptions: new PdfLoadOptions {
                Limits = new PdfReadLimits { MaxInputBytes = source.Length }
            });

        Assert.Single(report.Pages);
        Assert.Equal(stream.Length, stream.Position);
    }
}
