using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public class PdfIncrementalObjectWriterTests {
    [Fact]
    public void AutomaticFormat_FollowsFinalClassicSectionAfterEarlierStream() {
        byte[] source = PdfExternalDocumentCompatibilityTests.BuildXrefStreamPdfWithTrailingStaleDuplicatePage();
        var (objects, trailer) = PdfSyntax.ParseObjects(source);
        int number = objects.Keys.Max() + 1;
        objects[number] = new PdfIndirectObject(number, 0, PdfInfoDictionaryBuilder.BuildDictionary(new PdfDocumentProperties { Title = "Classic revision" }));
        byte[] classic = PdfIncrementalObjectWriter.Append(source, objects, PdfSyntax.ReadDocumentSecurityInfo(source), trailer,
            new[] { number }, infoObjectNumberOverride: number, format: PdfIncrementalXrefFormat.ClassicTable);
        Assert.True(PdfSyntax.ReadDocumentSecurityInfo(classic).HasXrefStreams);

        byte[] output = PdfIncrementalUpdater.UpdateMetadata(classic, title: "Automatic revision");
        PdfDocumentSecurityInfo security = PdfSyntax.ReadDocumentSecurityInfo(output);
        Assert.Equal((byte)'x', output[security.LastStartXrefOffset!.Value]);
        Assert.True(output.AsSpan(0, classic.Length).SequenceEqual(classic));
        Assert.Equal("Automatic revision", PdfInspector.Inspect(output).Properties.Title);
    }

    [Fact]
    public void Append_XrefStreamRevisionPreservesPrefixAndReadsUpdatedObject() {
        byte[] source = PdfDocument.Create()
            .WithInfo(title: "Original xref-stream title")
            .Paragraph(paragraph => paragraph.AddText("Xref stream revision body"))
            .ToBytes();
        PdfDocumentSecurityInfo before = PdfSyntax.ReadDocumentSecurityInfo(source);
        var (objects, trailerRaw) = PdfSyntax.ParseObjects(source);
        int infoObjectNumber = objects.Keys.Max() + 1;
        byte[] infoObject = PdfObjectBytes.WrapIndirectObject(
            infoObjectNumber,
            PdfInfoDictionaryBuilder.Build(new PdfDocumentProperties { Title = "Updated xref-stream title" }));

        byte[] updated = PdfIncrementalObjectWriter.Append(
            source,
            objects,
            before,
            trailerRaw,
            rawObjects: new[] { (infoObjectNumber, infoObject) },
            infoObjectNumberOverride: infoObjectNumber,
            format: PdfIncrementalXrefFormat.XrefStream);

        Assert.True(updated.AsSpan(0, source.Length).SequenceEqual(source));
        Assert.Equal("Updated xref-stream title", PdfInspector.Inspect(updated).Properties.Title);
        PdfDocumentSecurityInfo after = PdfSyntax.ReadDocumentSecurityInfo(updated);
        Assert.True(after.HasXrefStreams);
        Assert.True(after.HasIncrementalUpdates);
        Assert.True(after.RevisionCount > before.RevisionCount);
        Assert.Equal(before.LastStartXrefOffset, after.Revisions[after.Revisions.Count - 1].PreviousXrefOffset);
    }

    [Fact]
    public void Append_ClassicRevisionRejectsDuplicateRawObjectNumbers() {
        byte[] source = PdfDocument.Create()
            .Paragraph(paragraph => paragraph.AddText("Duplicate raw object source"))
            .ToBytes();
        PdfDocumentSecurityInfo security = PdfSyntax.ReadDocumentSecurityInfo(source);
        var (objects, trailerRaw) = PdfSyntax.ParseObjects(source);
        int objectNumber = objects.Keys.Max() + 1;
        byte[] raw = PdfObjectBytes.WrapIndirectObject(objectNumber, PdfInfoDictionaryBuilder.Build(new PdfDocumentProperties()));

        ArgumentException exception = Assert.Throws<ArgumentException>(() => PdfIncrementalObjectWriter.Append(
            source,
            objects,
            security,
            trailerRaw,
            rawObjects: new[] { (objectNumber, raw), (objectNumber, raw) },
            format: PdfIncrementalXrefFormat.ClassicTable));

        Assert.Contains("unique object numbers", exception.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void UpdateMetadata_AppendsXrefStreamRevisionToXrefStreamInput() {
        byte[] source = PdfExternalDocumentCompatibilityTests.BuildXrefStreamPdfWithTrailingStaleDuplicatePage();
        PdfAppendOnlyMutationReport capability = PdfIncrementalUpdater.AnalyzeAppendOnlyMutation(source);
        PdfDocumentSecurityInfo sourceSecurity = PdfSyntax.ReadDocumentSecurityInfo(source);

        byte[] updated = PdfIncrementalUpdater.UpdateMetadata(source, title: "Xref stream public workflow");

        Assert.True(capability.CanAppendMetadata);
        Assert.False(sourceSecurity.BlocksOfficeIMOAppendOnlyMutation);
        Assert.True(updated.AsSpan(0, source.Length).SequenceEqual(source));
        Assert.Equal("Xref stream public workflow", PdfInspector.Inspect(updated).Properties.Title);
        PdfDocumentSecurityInfo security = PdfSyntax.ReadDocumentSecurityInfo(updated);
        Assert.True(security.HasXrefStreams);
        Assert.True(security.HasIncrementalUpdates);
        Assert.True(security.RevisionCount >= 2);
    }
}
