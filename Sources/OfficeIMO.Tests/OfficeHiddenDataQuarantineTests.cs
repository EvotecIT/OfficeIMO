using OfficeIMO.Pdf;
using OfficeIMO.Word;

namespace OfficeIMO.Tests;

/// <summary>Hidden-data removal through the public API only: this project has no access to the PDF engine's internals.</summary>
public sealed class OfficeHiddenDataQuarantineTests {
    private const string Payload = "quarantined payload 7f3a";

    [Fact]
    public void PdfAttachmentRemovalHandsTheRemovedFileBack() {
        using PdfDocument pdf = PdfDocument.Load(BuildPdf());

        OfficeHiddenDataResult result = pdf.RemoveHiddenData(new OfficeHiddenDataOptions {
            Kinds = OfficeHiddenDataKinds.ActiveContent | OfficeHiddenDataKinds.Attachments,
            QuarantineAttachments = true
        });

        OfficeQuarantinedAttachment attachment = Assert.Single(result.Quarantined);
        Assert.Equal("payload.txt", attachment.Name);
        Assert.Equal("text/plain", attachment.ContentType);
        Assert.Equal(Encoding.ASCII.GetBytes(Payload), attachment.ToArray());
        Assert.Equal(Payload.Length, attachment.Length);

        byte[] cleaned = result.ToArray();
        using PdfDocument saved = PdfDocument.Load(cleaned);
        Assert.Empty(saved.Attachments.Extract());
        Assert.False(saved.Inspect().HasEmbeddedFiles);
        Assert.DoesNotContain(Payload, Encoding.ASCII.GetString(cleaned), StringComparison.Ordinal);
    }

    [Fact]
    public void PdfActiveContentRemovalKeepsOrdinaryLinksAndDropsUnsafeActions() {
        using PdfDocument pdf = PdfDocument.Load(BuildPdf());

        OfficeHiddenDataResult result = pdf.RemoveHiddenData(new OfficeHiddenDataOptions {
            Kinds = OfficeHiddenDataKinds.ActiveContent | OfficeHiddenDataKinds.Attachments,
            QuarantineAttachments = true
        });

        using PdfDocument saved = PdfDocument.Load(result.ToArray());
        PdfDocumentInfo info = saved.Inspect();
        IReadOnlyList<string?> uris = info.LinkAnnotations.Select(link => link.Uri).ToList();
        Assert.Contains("https://example.com/safe", uris);
        Assert.Contains("mailto:team@example.com", uris);
        Assert.DoesNotContain(uris, uri => uri != null && uri.StartsWith("javascript:", StringComparison.OrdinalIgnoreCase));
        Assert.DoesNotContain("Launch", info.AnnotationActionTypes);
        Assert.Contains(result.Report.Findings, finding =>
            finding.Kind == OfficeHiddenDataKinds.ActiveContent && finding.Outcome == OfficeHiddenDataOutcome.Removed);
    }

    [Fact]
    public void PdfAttachmentRemovalWithoutQuarantineReturnsNothing() {
        using PdfDocument pdf = PdfDocument.Load(BuildPdf());

        OfficeHiddenDataResult result = pdf.RemoveHiddenData(new OfficeHiddenDataOptions { Kinds = OfficeHiddenDataKinds.Attachments });

        Assert.Empty(result.Quarantined);
        using PdfDocument saved = PdfDocument.Load(result.ToArray());
        Assert.Empty(saved.Attachments.Extract());
    }

    [Fact]
    public void PdfQuarantineIncludesAttachedContentCredentials() {
        byte[] keep = Encoding.UTF8.GetBytes("keep");
        byte[] manifest = CreateManifestStore();
        byte[] source;
        using (PdfDocument created = PdfDocument.Create(new PdfCreateOptions()
            .AddEmbeddedFile(new PdfEmbeddedFile("keep.txt", keep, "text/plain", PdfAssociatedFileRelationship.Supplement))
            .AddEmbeddedFile(new PdfEmbeddedFile("content-credential.c2pa", manifest, "application/c2pa", PdfAssociatedFileRelationship.C2paManifest)))) {
            source = created.Compose(builder => builder.Content(content => content.Paragraph("PDF provenance"))).ToBytes();
        }
        using PdfDocument pdf = PdfDocument.Load(source);

        OfficeHiddenDataResult result = pdf.RemoveHiddenData(new OfficeHiddenDataOptions {
            Kinds = OfficeHiddenDataKinds.Attachments,
            QuarantineAttachments = true
        });

        Assert.Equal(new[] { "content-credential.c2pa", "keep.txt" }, result.Quarantined.Select(item => item.Name).OrderBy(name => name, StringComparer.Ordinal));
        OfficeQuarantinedAttachment credential = result.Quarantined.Single(item => item.Name == "content-credential.c2pa");
        Assert.Equal(manifest, credential.ToArray());
        Assert.Equal("application/c2pa", credential.ContentType);
        Assert.Equal(keep, result.Quarantined.Single(item => item.Name == "keep.txt").ToArray());
        using PdfDocument saved = PdfDocument.Load(result.ToArray());
        Assert.Empty(saved.Attachments.Extract());
    }

    [Fact]
    public void FormatsWithoutAttachmentRemovalReturnAnEmptyList() {
        byte[] docx;
        using (var stream = new MemoryStream()) {
            using (WordDocument document = WordDocument.Create()) {
                document.Properties.Author = "Private Author";
                document.AddParagraph("Shared text");
                document.Save(stream);
            }
            docx = stream.ToArray();
        }

        OfficeHiddenDataResult result = OfficeDocument.RemoveHiddenData(docx, "shared.docx", new OfficeHiddenDataOptions {
            Kinds = OfficeHiddenDataKinds.Default | OfficeHiddenDataKinds.Attachments,
            QuarantineAttachments = true
        });

        Assert.Empty(result.Quarantined);
        Assert.True(result.Length > 0);
    }

    // A one-page PDF with an embedded text file, a launch link, a javascript: link and ordinary web and mail links.
    private static byte[] BuildPdf() {
        string pdf = string.Join("\n", new[] {
            "%PDF-1.7",
            "1 0 obj",
            "<< /Type /Catalog /Pages 2 0 R /Names << /EmbeddedFiles << /Names [(payload.txt) 10 0 R] >> >> >>",
            "endobj",
            "2 0 obj",
            "<< /Type /Pages /Count 1 /Kids [3 0 R] >>",
            "endobj",
            "3 0 obj",
            "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 320 220] /Contents 4 0 R /Annots [5 0 R 6 0 R 7 0 R 8 0 R] >>",
            "endobj",
            "4 0 obj",
            "<< /Length 0 >>",
            "stream",
            string.Empty,
            "endstream",
            "endobj",
            "5 0 obj",
            "<< /Type /Annot /Subtype /Link /Rect [20 160 120 180] /A << /S /Launch /F (tool.exe) >> >>",
            "endobj",
            "6 0 obj",
            "<< /Type /Annot /Subtype /Link /Rect [20 120 180 140] /A << /S /URI /URI (https://example.com/safe) >> >>",
            "endobj",
            "7 0 obj",
            "<< /Type /Annot /Subtype /Link /Rect [20 80 180 100] /A << /S /URI /URI (mailto:team@example.com) >> >>",
            "endobj",
            "8 0 obj",
            "<< /Type /Annot /Subtype /Link /Rect [20 40 180 60] /A << /S /URI /URI (javascript:alert('unsafe')) >> >>",
            "endobj",
            "10 0 obj",
            "<< /Type /Filespec /F (payload.txt) /UF (payload.txt) /EF << /F 11 0 R >> >>",
            "endobj",
            "11 0 obj",
            "<< /Type /EmbeddedFile /Subtype /text#2Fplain /Length " + Payload.Length + " >>",
            "stream",
            Payload,
            "endstream",
            "endobj",
            "trailer",
            "<< /Root 1 0 R /Size 12 >>",
            "%%EOF"
        }) + "\n";
        return Encoding.ASCII.GetBytes(pdf);
    }

    // The smallest structurally valid C2PA manifest store: a store holding one manifest with assertions, a claim and a signature.
    private static byte[] CreateManifestStore() {
        byte[] Box(string type, params byte[][] parts) {
            byte[] payload = parts.SelectMany(part => part).ToArray();
            byte[] box = new byte[payload.Length + 8];
            box[0] = (byte)(box.Length >> 24);
            box[1] = (byte)(box.Length >> 16);
            box[2] = (byte)(box.Length >> 8);
            box[3] = (byte)box.Length;
            Encoding.Latin1.GetBytes(type).CopyTo(box, 4);
            payload.CopyTo(box, 8);
            return box;
        }
        byte[] Description(string code, string label) => Box("jumd",
            Encoding.Latin1.GetBytes(code), new byte[] { 0x00, 0x11, 0x00, 0x10, 0x80, 0x00, 0x00, 0xAA, 0x00, 0x38, 0x9B, 0x71 },
            new byte[] { 0x03 }, Encoding.Latin1.GetBytes(label + "\0"));
        byte[] emptyCbor = Box("cbor", new byte[] { 0xA0 });
        byte[] assertions = Box("jumb", Description("c2as", "c2pa.assertions"), Box("jumb", Description("c2ac", "c2pa.test"), emptyCbor));
        byte[] claim = Box("jumb", Description("c2cl", "c2pa.claim"), emptyCbor);
        byte[] signature = Box("jumb", Description("c2cs", "c2pa.signature"), emptyCbor);
        return Box("jumb", Description("c2pa", "c2pa"), Box("jumb", Description("c2ma", "m"), assertions, claim, signature));
    }
}
