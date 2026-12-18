using System.Globalization;
using System.Text;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public class PdfIncrementalUpdaterTests {
    [Theory]
    [InlineData(PdfStandardEncryptionAlgorithm.Aes256)]
    [InlineData(PdfStandardEncryptionAlgorithm.Aes128)]
    [InlineData(PdfStandardEncryptionAlgorithm.LegacyRc4)]
    public void UpdateMetadata_AppendsEncryptedRevisionWithOwnerAuthorization(PdfStandardEncryptionAlgorithm algorithm) {
        var encryption = new PdfStandardEncryptionOptions("open") {
            OwnerPassword = "owner",
            Algorithm = algorithm
        };
        byte[] original = PdfDocument.Create(new PdfCreateOptions { IncludeXmpMetadata = true }.Encryption(encryption))
            .WithInfo(title: "Encrypted original", author: "Encrypted author")
            .Paragraph(paragraph => paragraph.AddText("Encrypted incremental body"))
            .ToBytes();
        var ownerOptions = new PdfLoadOptions { Password = "owner" };
        var userOptions = new PdfLoadOptions { Password = "open" };
        PdfDocumentSecurityInfo before = PdfSyntax.ReadDocumentSecurityInfo(original, ownerOptions);

        byte[] updated = PdfIncrementalUpdater.UpdateMetadata(
            original,
            title: "Encrypted updated",
            readOptions: ownerOptions);

        Assert.True(updated.AsSpan(0, original.Length).SequenceEqual(original));
        Assert.Equal(OfficePasswordFailureReason.Required, Assert.Throws<OfficePasswordException>(() => PdfInspector.Inspect(updated)).Reason);
        Assert.Equal(OfficePasswordFailureReason.Incorrect, Assert.Throws<OfficePasswordException>(() => PdfInspector.Inspect(updated, new PdfLoadOptions { Password = "wrong" })).Reason);
        PdfDocumentInfo userInfo = PdfInspector.Inspect(updated, userOptions);
        PdfDocumentSecurityInfo after = PdfSyntax.ReadDocumentSecurityInfo(updated, ownerOptions);
        Assert.Equal("Encrypted updated", userInfo.Properties.Title);
        Assert.Equal("Encrypted updated", userInfo.XmpMetadata!.Title);
        Assert.Equal("Encrypted author", userInfo.Properties.Author);
        Assert.Contains(
            "Encrypted incremental body",
            PdfTextExtractor.ExtractAllText(updated, (PdfTextLayoutOptions?)null, userOptions),
            StringComparison.Ordinal);
        Assert.True(after.HasEncryption);
        Assert.Equal(before.EncryptObjectNumber, after.EncryptObjectNumber);
        Assert.True(after.HasTrailerId);
        Assert.True(after.HasIncrementalUpdates);
        Assert.Equal(before.LastStartXrefOffset, after.Revisions[after.Revisions.Count - 1].PreviousXrefOffset);
        string appended = PdfEncoding.Latin1GetString(updated, original.Length, updated.Length - original.Length);
        Assert.Contains("/Encrypt " + before.EncryptObjectNumber + " 0 R", appended, StringComparison.Ordinal);
        Assert.Contains("/ID [", appended, StringComparison.Ordinal);
    }

    [Fact]
    public void UpdateMetadata_SynchronizesXmpAndPreservesExtensionSchemas() {
        var options = new PdfCreateOptions { IncludeXmpMetadata = true }
            .ElectronicInvoiceMetadata(new PdfElectronicInvoiceMetadata("ORDER", "invoice.xml", "1.0", "EN 16931"));
        byte[] original = PdfDocument.Create(options)
            .WithInfo(title: "Original XMP", author: "Original author", keywords: "first; second")
            .Paragraph(paragraph => paragraph.AddText("XMP extension preservation"))
            .ToBytes();

        byte[] updated = PdfIncrementalUpdater.UpdateMetadata(
            original,
            title: "Synchronized XMP",
            author: string.Empty,
            keywords: "third, fourth");
        PdfDocumentInfo info = PdfInspector.Inspect(updated);

        Assert.True(updated.AsSpan(0, original.Length).SequenceEqual(original));
        Assert.Equal("Synchronized XMP", info.Properties.Title);
        Assert.Null(info.Properties.Author);
        Assert.Equal("third, fourth", info.Properties.Keywords);
        Assert.Equal("Synchronized XMP", info.XmpMetadata!.Title);
        Assert.Null(info.XmpMetadata.Creator);
        Assert.Equal(new[] { "third", "fourth" }, info.XmpMetadata.Subjects);
        Assert.Equal("ORDER", info.XmpMetadata.ElectronicInvoiceDocumentType);
        Assert.Equal("invoice.xml", info.XmpMetadata.ElectronicInvoiceDocumentFileName);
        Assert.Equal("EN 16931", info.XmpMetadata.ElectronicInvoiceConformanceLevel);
    }

    [Fact]
    public void AppendMetadataRevision_CanCreateSynchronizedXmpPacket() {
        byte[] original = PdfDocument.Create()
            .WithInfo(title: "Info only")
            .Paragraph(paragraph => paragraph.AddText("Create XMP append"))
            .ToBytes();

        PdfDocument updated = PdfDocument.Load(original).Edited(copy => copy.UpdateProperties(new PdfDocumentProperties { Title = "Created XMP", Keywords = "one;two" }, new PdfMetadataUpdateOptions { AppendRevision = true, SynchronizeXmp = true }));
        PdfDocumentInfo info = updated.Inspect();

        Assert.Equal("Created XMP", info.Properties.Title);
        Assert.Equal("Created XMP", info.XmpMetadata!.Title);
        Assert.Equal(new[] { "one", "two" }, info.XmpMetadata.Subjects);
    }

    [Fact]
    public void FluentAppendMetadataRevision_ReusesEncryptedDocumentReadOptions() {
        byte[] original = PdfDocument.Create(new PdfCreateOptions().Encryption("open", "owner"))
            .WithInfo(title: "Before fluent append")
            .Paragraph(paragraph => paragraph.AddText("Fluent encrypted body"))
            .ToBytes();
        var ownerOptions = new PdfLoadOptions { Password = "owner" };

        PdfDocument updated = PdfDocument.Load(original, ownerOptions).Edited(copy => copy.UpdateProperties(new PdfDocumentProperties { Title = "After fluent append" }, new PdfMetadataUpdateOptions { AppendRevision = true }));

        Assert.Equal("After fluent append", updated.Reader.Metadata().Title);
        Assert.Contains("Fluent encrypted body", updated.Reader.Text(), StringComparison.Ordinal);
    }

    [Fact]
    public void UpdateMetadata_AppendsIncrementalRevisionAndPreservesContent() {
        byte[] original = PdfDocument.Create()
            .WithInfo(title: "Original title", author: "Original author")
            .Paragraph(paragraph => paragraph.AddText("Incremental update body text"))
            .ToBytes();

        byte[] updated = PdfIncrementalUpdater.UpdateMetadata(original, title: "Updated title");
        PdfDocumentInfo info = PdfInspector.Inspect(updated);

        Assert.True(updated.Length > original.Length);
        Assert.Equal("Updated title", info.Properties.Title);
        Assert.Equal("Original author", info.Properties.Author);
        Assert.Contains("Incremental update body text", PdfTextExtractor.ExtractAllText(updated), StringComparison.Ordinal);
        Assert.True(info.Security.HasIncrementalUpdates);
        Assert.True(info.Security.HasPreviousRevision);
        Assert.True(info.Security.RevisionCount >= 2);
        Assert.Contains(info.Security.Revisions, revision => revision.HasPreviousRevision);
    }

    [Fact]
    public void UpdateMetadata_PreservesCatalogReferenceGenerationInAppendedTrailer() {
        byte[] original = BuildMetadataPdfWithCatalogGeneration();

        byte[] updated = PdfIncrementalUpdater.UpdateMetadata(original, title: "Updated title");

        string updatedText = PdfEncoding.Latin1GetString(updated);
        int appendedTrailer = updatedText.LastIndexOf("trailer", StringComparison.Ordinal);
        Assert.True(appendedTrailer >= PdfEncoding.Latin1GetString(original).Length);
        Assert.Contains("/Root 1 2 R", updatedText.Substring(appendedTrailer), StringComparison.Ordinal);
        Assert.Equal("Updated title", PdfInspector.Inspect(updated).Properties.Title);
    }

    [Theory]
    [InlineData(99, null)]
    [InlineData(6, "<< /Type /Metadata >>")]
    public void SynchronizeMetadata_RejectsUnreadableExistingMetadataReferences(
        int metadataObjectNumber,
        string? metadataObjectBody) {
        byte[] original = BuildMetadataPdfWithCatalogGeneration(metadataObjectNumber, metadataObjectBody);

        PdfMutationPlan plan = PdfMutationPlanner.Plan(
            original,
            PdfMutationOperation.SynchronizeMetadata,
            executionPreference: PdfMutationExecutionPreference.RequireAppendOnly);

        Assert.False(plan.CanExecute);
        Assert.False(plan.AppendOnlyAvailable);
        Assert.Throws<PdfMutationBlockedException>(() => PdfMutationPlanner.RequireAppendOnly(
            original,
            PdfMutationOperation.SynchronizeMetadata));
        Assert.False(PdfMutationPlanner.Plan(
            original,
            PdfMutationOperation.UpdateMetadata,
            executionPreference: PdfMutationExecutionPreference.RequireAppendOnly).CanExecute);

        Assert.Throws<PdfMutationBlockedException>(() =>
            PdfIncrementalUpdater.SynchronizeMetadata(original, title: "Must not replace existing metadata"));
    }

    [Fact]
    public void UpdateMetadata_UsesTheActiveTrailerRootInsteadOfThePreviousRevisionRoot() {
        byte[] original = PdfDocument.Create()
            .Paragraph(paragraph => paragraph.AddText("Active catalog body"))
            .ToBytes();
        PdfDocumentSecurityInfo originalSecurity = PdfSyntax.ReadDocumentSecurityInfo(original);
        int originalRoot = originalSecurity.RootObjectNumber!.Value;
        var (objects, _) = PdfSyntax.ParseObjects(original);
        var originalCatalog = Assert.IsType<PdfDictionary>(objects[originalRoot].Value);
        var pagesReference = Assert.IsType<PdfReference>(originalCatalog.Items["Pages"]);
        int activeRoot = objects.Keys.Max() + 1;
        byte[] crafted = AppendCatalogRevision(original, activeRoot, pagesReference, originalSecurity.LastStartXrefOffset!.Value);

        PdfDocumentSecurityInfo craftedSecurity = PdfSyntax.ReadDocumentSecurityInfo(crafted);
        Assert.Equal(activeRoot, craftedSecurity.RootObjectNumber);

        byte[] updated = PdfIncrementalUpdater.UpdateMetadata(crafted, title: "Active root retained");
        string appended = PdfEncoding.Latin1GetString(updated, crafted.Length, updated.Length - crafted.Length);

        Assert.Contains("/Root " + activeRoot.ToString(CultureInfo.InvariantCulture) + " 0 R", appended, StringComparison.Ordinal);
        Assert.DoesNotContain("/Root " + originalRoot.ToString(CultureInfo.InvariantCulture) + " 0 R", appended, StringComparison.Ordinal);
        Assert.Equal("Active root retained", PdfInspector.Inspect(updated).Properties.Title);
    }

    private static byte[] BuildMetadataPdfWithCatalogGeneration(
        int? metadataObjectNumber = null,
        string? metadataObjectBody = null) {
        string metadataEntry = metadataObjectNumber.HasValue
            ? " /Metadata " + metadataObjectNumber.Value.ToString(CultureInfo.InvariantCulture) + " 0 R"
            : string.Empty;
        var entries = new List<(int ObjectNumber, int Generation, string Body)> {
            (1, 2, "<< /Type /Catalog /Pages 2 0 R" + metadataEntry + " >>"),
            (2, 0, "<< /Type /Pages /Count 1 /Kids [3 0 R] >>"),
            (3, 0, "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 300 300] /Resources << /Font << /F1 4 0 R >> >> /Contents 5 0 R >>"),
            (4, 0, "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>"),
            (5, 0, BuildStream(Encoding.ASCII.GetBytes("BT /F1 12 Tf 72 720 Td (Metadata generation) Tj ET")))
        };
        if (metadataObjectNumber.HasValue && metadataObjectBody is not null) {
            entries.Add((metadataObjectNumber.Value, 0, metadataObjectBody));
        }

        var builder = new StringBuilder();
        builder.AppendLine("%PDF-1.7");
        foreach ((int objectNumber, int generation, string body) in entries) {
            builder.Append(objectNumber.ToString(CultureInfo.InvariantCulture)).Append(' ')
                .Append(generation.ToString(CultureInfo.InvariantCulture)).AppendLine(" obj");
            builder.AppendLine(body);
            builder.AppendLine("endobj");
        }

        builder.AppendLine("trailer");
        int size = entries.Max(static entry => entry.ObjectNumber) + 1;
        builder.Append("<< /Root 1 2 R /Size ")
            .Append(size.ToString(CultureInfo.InvariantCulture))
            .AppendLine(" >>");
        builder.AppendLine("startxref");
        builder.AppendLine("123");
        builder.AppendLine("%%EOF");
        return Encoding.ASCII.GetBytes(builder.ToString());
    }

    private static byte[] AppendCatalogRevision(byte[] source, int activeRoot, PdfReference pagesReference, int previousXrefOffset) {
        var builder = new StringBuilder(Encoding.ASCII.GetString(source));
        if (builder.Length > 0 && builder[builder.Length - 1] != '\n') {
            builder.AppendLine();
        }

        int objectOffset = Encoding.ASCII.GetByteCount(builder.ToString());
        builder.Append(activeRoot.ToString(CultureInfo.InvariantCulture)).AppendLine(" 0 obj");
        builder.Append("<< /Type /Catalog /Pages ")
            .Append(pagesReference.ObjectNumber.ToString(CultureInfo.InvariantCulture)).Append(' ')
            .Append(pagesReference.Generation.ToString(CultureInfo.InvariantCulture)).AppendLine(" R >>");
        builder.AppendLine("endobj");
        int xrefOffset = Encoding.ASCII.GetByteCount(builder.ToString());
        builder.AppendLine("xref");
        builder.Append(activeRoot.ToString(CultureInfo.InvariantCulture)).AppendLine(" 1");
        builder.Append(objectOffset.ToString("D10", CultureInfo.InvariantCulture)).AppendLine(" 00000 n ");
        builder.AppendLine("trailer");
        builder.Append("<< /Size ").Append((activeRoot + 1).ToString(CultureInfo.InvariantCulture))
            .Append(" /Root ").Append(activeRoot.ToString(CultureInfo.InvariantCulture)).Append(" 0 R /Prev ")
            .Append(previousXrefOffset.ToString(CultureInfo.InvariantCulture)).AppendLine(" >>");
        builder.AppendLine("startxref");
        builder.AppendLine(xrefOffset.ToString(CultureInfo.InvariantCulture));
        builder.AppendLine("%%EOF");
        return Encoding.ASCII.GetBytes(builder.ToString());
    }

    private static string BuildStream(byte[] data) =>
        "<< /Length " + data.Length.ToString(CultureInfo.InvariantCulture) + " >>\nstream\n" +
        Encoding.ASCII.GetString(data) +
        "\nendstream";
}
