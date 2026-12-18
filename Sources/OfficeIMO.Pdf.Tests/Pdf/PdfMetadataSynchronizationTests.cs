using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public class PdfMetadataSynchronizationTests {
    [Fact]
    public void GeneratedInfoDictionaryEncodesUnicodeWithoutPdfSyntaxInjection() {
        const string title = "\u0129 /Author \u0128Injected";

        byte[] pdf = PdfDocument.Create()
            .WithInfo(title: title)
            .Paragraph(paragraph => paragraph.AddText("Metadata encoding"))
            .ToBytes();
        PdfDocumentInfo info = PdfInspector.Inspect(pdf);
        string raw = PdfEncoding.Latin1GetString(pdf);

        Assert.Equal(title, info.Properties.Title);
        Assert.Null(info.Properties.Author);
        Assert.DoesNotContain(") /Author (Injected", raw, StringComparison.Ordinal);
    }

    [Fact]
    public void SynchronizeMetadata_UpdatesInfoAndXmpWhilePreservingCustomSchema() {
        var options = new PdfCreateOptions { IncludeXmpMetadata = true }
            .ElectronicInvoiceMetadata(new PdfElectronicInvoiceMetadata("ORDER", "invoice.xml", "1.0", "EN 16931"));
        byte[] source = PdfDocument.Create(options)
            .WithInfo(
                title: "Original title",
                author: "Original author",
                subject: "Preserved subject",
                keywords: "first; second")
            .Paragraph(paragraph => paragraph.AddText("Full rewrite metadata synchronization"))
            .ToBytes();

        PdfMutationPlan plan = PdfMutationPlanner.Plan(
            source,
            PdfMutationOperation.SynchronizeMetadata,
            executionPreference: PdfMutationExecutionPreference.RequireFullRewrite);
        byte[] updated = PdfMetadataEditor.SynchronizeMetadata(
            source,
            title: "Synchronized title",
            author: string.Empty,
            keywords: "third, fourth");
        PdfDocumentInfo info = PdfInspector.Inspect(updated);

        Assert.Equal(PdfMutationExecutionMode.FullRewrite, plan.ExecutionMode);
        Assert.Contains(PdfMutationStructure.InfoDictionary, plan.AffectedStructures);
        Assert.Contains(PdfMutationStructure.XmpMetadata, plan.AffectedStructures);
        Assert.Contains(PdfMutationProof.MetadataReadback, plan.RequiredProofs);
        Assert.Equal("Synchronized title", info.Properties.Title);
        Assert.Null(info.Properties.Author);
        Assert.Equal("Preserved subject", info.Properties.Subject);
        Assert.Equal("third, fourth", info.Properties.Keywords);
        Assert.Equal("Synchronized title", info.XmpMetadata!.Title);
        Assert.Null(info.XmpMetadata.Creator);
        Assert.Equal("Preserved subject", info.XmpMetadata.Description);
        Assert.Equal(new[] { "third", "fourth" }, info.XmpMetadata.Subjects);
        Assert.Equal("ORDER", info.XmpMetadata.ElectronicInvoiceDocumentType);
        Assert.Equal("invoice.xml", info.XmpMetadata.ElectronicInvoiceDocumentFileName);
        Assert.Equal("EN 16931", info.XmpMetadata.ElectronicInvoiceConformanceLevel);
        Assert.Contains("Full rewrite metadata synchronization", PdfTextExtractor.ExtractAllText(updated), StringComparison.Ordinal);
        Assert.False(info.Security.HasIncrementalUpdates);
    }

    [Fact]
    public void FluentSynchronizeMetadata_CreatesXmpWhenMissing() {
        byte[] source = PdfDocument.Create()
            .WithInfo(title: "Info only", author: "Existing author")
            .Paragraph(paragraph => paragraph.AddText("Create synchronized XMP"))
            .ToBytes();

        PdfDocument updated = PdfDocument.Load(source).Edited(copy => copy.UpdateProperties(new PdfDocumentProperties { Title = "Created XMP", Keywords = "one; two" }, new PdfMetadataUpdateOptions { SynchronizeXmp = true }));
        PdfDocumentInfo info = updated.Inspect();

        Assert.Equal("Created XMP", info.Properties.Title);
        Assert.Equal("Existing author", info.Properties.Author);
        Assert.Equal("Created XMP", info.XmpMetadata!.Title);
        Assert.Equal("Existing author", info.XmpMetadata.Creator);
        Assert.Equal(new[] { "one", "two" }, info.XmpMetadata.Subjects);
    }

    [Fact]
    public void SynchronizeMetadata_CanPreserveMissingXmpByPolicy() {
        byte[] source = PdfDocument.Create()
            .WithInfo(title: "Info only")
            .Paragraph(paragraph => paragraph.AddText("No XMP creation"))
            .ToBytes();

        byte[] updated = PdfMetadataEditor.SynchronizeMetadata(
            source,
            title: "Still Info only",
            createXmpMetadata: false);
        PdfDocumentInfo info = PdfInspector.Inspect(updated);

        Assert.Equal("Still Info only", info.Properties.Title);
        Assert.Null(info.XmpMetadata);
    }

    [Fact]
    public void IncrementalSynchronizeMetadata_PreservesPrefixAndCustomXmpSchemas() {
        var options = new PdfCreateOptions { IncludeXmpMetadata = true }
            .ElectronicInvoiceMetadata(new PdfElectronicInvoiceMetadata("ORDER", "invoice.xml", "1.0", "EN 16931"));
        byte[] source = PdfDocument.Create(options)
            .WithInfo(title: "Original", author: "Existing author")
            .Paragraph(paragraph => paragraph.AddText("Append-only synchronized metadata"))
            .ToBytes();

        PdfMutationPlan plan = PdfMutationPlanner.Plan(
            source,
            PdfMutationOperation.SynchronizeMetadata,
            executionPreference: PdfMutationExecutionPreference.RequireAppendOnly);
        byte[] updated = PdfIncrementalUpdater.SynchronizeMetadata(
            source,
            title: "Incremental title",
            keywords: "one; two");
        PdfDocumentInfo info = PdfInspector.Inspect(updated);

        Assert.Equal(PdfMutationExecutionMode.AppendOnly, plan.ExecutionMode);
        Assert.True(updated.AsSpan(0, source.Length).SequenceEqual(source));
        Assert.Equal("Incremental title", info.Properties.Title);
        Assert.Equal("Incremental title", info.XmpMetadata!.Title);
        Assert.Equal("Existing author", info.XmpMetadata.Creator);
        Assert.Equal(new[] { "one", "two" }, info.XmpMetadata.Subjects);
        Assert.Equal("ORDER", info.XmpMetadata.ElectronicInvoiceDocumentType);
        Assert.Equal("invoice.xml", info.XmpMetadata.ElectronicInvoiceDocumentFileName);
        Assert.Contains("Append-only synchronized metadata", PdfTextExtractor.ExtractAllText(updated), StringComparison.Ordinal);
        Assert.True(info.Security.HasIncrementalUpdates);
    }

    [Fact]
    public void TrySynchronizeMetadata_SelectsAppendOnlyForAnExistingRevision() {
        byte[] source = PdfDocument.Create()
            .WithInfo(title: "Original")
            .Paragraph(paragraph => paragraph.AddText("Existing revision body"))
            .ToBytes();
        byte[] revised = PdfIncrementalUpdater.UpdateMetadata(source, author: "First revision");

        PdfOperationResult<PdfDocument> result = PdfDocument.Load(revised)
            .SynchronizeMetadataResult(title: "Second revision", createXmpMetadata: true);
        PdfDocument updated = result.RequireValue();
        PdfDocumentInfo info = updated.Inspect();

        Assert.Equal(PdfMutationExecutionMode.AppendOnly, result.MutationPlan!.ExecutionMode);
        Assert.True(updated.ToBytes().AsSpan(0, revised.Length).SequenceEqual(revised));
        Assert.Equal("Second revision", info.Properties.Title);
        Assert.Equal("Second revision", info.XmpMetadata!.Title);
        Assert.Equal("First revision", info.XmpMetadata.Creator);
        Assert.Contains("Existing revision body", updated.Reader.Text(), StringComparison.Ordinal);
    }

    [Fact]
    public void XmpSynchronizer_RejectsPacketsWithoutRdfInsteadOfDiscardingThem() {
        var metadata = new PdfDocumentProperties { Title = "Unsafe replacement" };

        InvalidOperationException exception = Assert.Throws<InvalidOperationException>(() =>
            PdfXmpMetadataSynchronizer.Synchronize("<x:xmpmeta xmlns:x=\"adobe:ns:meta/\" />", metadata));

        Assert.Contains("does not contain an RDF root", exception.Message, StringComparison.Ordinal);
    }
}
