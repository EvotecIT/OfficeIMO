using System.Text;
using OfficeIMO.Html;
using OfficeIMO.Html.Pdf;
using OfficeIMO.Pdf;
using OfficeIMO.Security;
using OfficeIMO.TestSupport;
using Xunit;
using PigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests.Pdf;

/// <summary>A full rewrite writes objects and the cross-reference the way its source does.</summary>
public sealed class PdfRewriteFileFormTests {
    private static readonly Dictionary<string, Func<PdfDocument, byte[]>> Edits = new() {
        ["metadata"] = source => source.Edited(copy => copy.UpdateProperties(new PdfDocumentProperties { Title = "Revised" })).ToBytes(),
        ["merge"] = source => source.Edited(copy => copy.Append(source)).ToBytes(),
        ["extraction"] = source => source.Pages.Extract(2, 3).ToBytes(),
        ["stamping"] = source => source.Edited(copy => copy.Stamp.Text("Draft copy")).ToBytes(),
        ["flattening"] = source => PdfDocument.Load(source.Annotations.Add(new PdfAnnotationCreateOptions { Contents = "Check this" }).ToDocument().ToBytes())
            .Annotations.Flatten().ToDocument().ToBytes(),
        ["redaction"] = source => source.Redactions.Apply(source.Redactions.Search(new PdfRedactionSearchOptions().AddLiteral("Confidential"))).Pdf
    };

    public static TheoryData<string> EditNames {
        get {
            var names = new TheoryData<string>();
            foreach (string name in Edits.Keys) names.Add(name);
            return names;
        }
    }

    [Theory]
    [MemberData(nameof(EditNames))]
    public void RewriteKeepsTheFormOfItsSource(string edit) {
        byte[] compact = Edits[edit](PdfDocument.Load(CreateSource(PdfFileVersion.Pdf17)));
        AssertForm(compact, "1.7", PdfFileForm.ObjectStreams);
        byte[] classic = Edits[edit](PdfDocument.Load(CreateSource(PdfFileVersion.Pdf14)));
        AssertForm(classic, "1.4", PdfFileForm.ClassicTable);
        Assert.True(compact.Length < classic.Length, $"{compact.Length} bytes compact, {classic.Length} bytes classic");
        if (edit == "redaction") {
            Assert.DoesNotContain("Confidential", PdfSyntaxText.Read(compact), StringComparison.Ordinal);
            using PigDocument independent = PigDocument.Open(compact);
            Assert.DoesNotContain("Confidential", ReadWords(independent), StringComparison.Ordinal);
        }
    }

    [Fact]
    public void TheDocumentThatSuppliesTheCatalogDecidesTheFormOfAMerge() {
        PdfDocument compact = PdfDocument.Load(CreateSource(PdfFileVersion.Pdf17));
        PdfDocument classic = PdfDocument.Load(CreateSource(PdfFileVersion.Pdf14));

        AssertForm(compact.Edited(copy => copy.Append(classic)).ToBytes(), "1.7", PdfFileForm.ObjectStreams);
        AssertForm(classic.Edited(copy => copy.Append(compact)).ToBytes(), "1.7", PdfFileForm.ClassicTable);
    }

    [Fact]
    public void CrossReferenceStreamWithoutObjectStreamsStaysThatWay() {
        byte[] source = PdfDocument.Load(CreateSource(PdfFileVersion.Pdf17)).Optimization
            .Apply(new PdfOptimizationOptions { XrefFormat = PdfOptimizationXrefFormat.XrefStream, KeepOriginalWhenNotSmaller = false }).Bytes;

        AssertForm(source, "1.7", PdfFileForm.CrossReferenceStream);
        AssertForm(Edits["stamping"](PdfDocument.Load(source)), "1.7", PdfFileForm.CrossReferenceStream);
    }

    [Fact]
    public void PdfA1SourceIsRewrittenAsAClassicFile() {
        byte[] source = CreateSource(PdfFileVersion.Pdf17, options => options.ConfigurePdfAGroundwork(PdfComplianceProfile.PdfA2B));
        Encoding latin1 = Encoding.GetEncoding(28591);
        string text = latin1.GetString(source);
        Assert.Contains("<pdfaid:part>2<", text, StringComparison.Ordinal);
        source = latin1.GetBytes(text.Replace("<pdfaid:part>2<", "<pdfaid:part>1<"));

        Assert.True(PdfDocument.Load(source).Inspect().Security.HasObjectStreams);
        foreach (string edit in new[] { "merge", "extraction", "stamping" }) {
            AssertForm(Edits[edit](PdfDocument.Load(source)), "1.7", PdfFileForm.ClassicTable);
        }
    }

    [Theory]
    [InlineData(PdfStandardEncryptionAlgorithm.LegacyRc4)]
    [InlineData(PdfStandardEncryptionAlgorithm.Aes128)]
    [InlineData(PdfStandardEncryptionAlgorithm.Aes256)]
    public void EncryptedSourceKeepsItsEncryptionAndObjectStreams(PdfStandardEncryptionAlgorithm algorithm) {
        byte[] source = CreateSource(PdfFileVersion.Pdf17, options => options.Encryption(new PdfStandardEncryptionOptions("open") {
            OwnerPassword = "owner",
            Algorithm = algorithm,
            AesCryptographyProvider = OfficeManagedAesCryptographyProvider.Default
        }));
        var password = new PdfLoadOptions { Password = "owner", AesCryptographyProvider = OfficeManagedAesCryptographyProvider.Default };

        foreach (string edit in new[] { "metadata", "merge", "extraction", "stamping" }) {
            byte[] edited = Edits[edit](PdfDocument.Load(source, password));
            PdfDocumentInfo info = PdfDocument.Load(edited, password).Inspect();
            Assert.True(info.Security.HasEncryption, edit);
            Assert.True(info.Security.HasObjectStreams, edit);
            using PigDocument independent = PigDocument.Open(edited, new UglyToad.PdfPig.ParsingOptions { Password = "open" });
            Assert.Equal(info.PageCount, independent.NumberOfPages);
            Assert.Contains("Closing", ReadWords(independent), StringComparison.Ordinal);
            // The link is in an object stream, which a reader decrypts first: one written unencrypted would not give it back.
            Assert.Contains(independent.GetPages().SelectMany(page => page.GetAnnotations()),
                annotation => annotation.Action is UglyToad.PdfPig.Actions.UriAction { Uri: "https://example.com/terms#1" });
        }
    }

    [Fact]
    public void AnObjectTooLargeForAnObjectStreamStandsOnItsOwnAndStaysEncrypted() {
        // An object stream holds up to one megabyte.
        string note = "Confidential note " + new string('n', 1_200_000);
        var password = new PdfLoadOptions { Password = "owner", AesCryptographyProvider = OfficeManagedAesCryptographyProvider.Default };
        byte[] plain = CreateSource(PdfFileVersion.Pdf17);
        byte[] encrypted = CreateSource(PdfFileVersion.Pdf17, options => options.Encryption(new PdfStandardEncryptionOptions("open") {
            OwnerPassword = "owner",
            Algorithm = PdfStandardEncryptionAlgorithm.Aes256,
            AesCryptographyProvider = OfficeManagedAesCryptographyProvider.Default
        }));

        Assert.Contains("Confidential note", AddNoteAndStamp(plain, new PdfLoadOptions()), StringComparison.Ordinal);
        Assert.DoesNotContain("Confidential note", AddNoteAndStamp(encrypted, password), StringComparison.Ordinal);

        string AddNoteAndStamp(byte[] source, PdfLoadOptions options) {
            PdfDocument annotated = PdfDocument.Load(source, options).Annotations.Add(new PdfAnnotationCreateOptions { Contents = note }).ToDocument();
            // An encrypted file gets the note as a revision, so stamping is what rewrites it.
            byte[] rewritten = Edits["stamping"](annotated);
            PdfDocument reopened = PdfDocument.Load(rewritten, options);
            Assert.True(reopened.Inspect().Security.HasObjectStreams);
            Assert.Contains(reopened.Inspect().Annotations, annotation => annotation.Contents == note);
            return Encoding.GetEncoding(28591).GetString(rewritten);
        }
    }

    [Theory]
    [InlineData(nameof(PdfReadLimits.MaxDecodedStreamBytes))]
    [InlineData(nameof(PdfReadLimits.MaxTotalDecodedStreamBytes))]
    [InlineData(nameof(PdfReadLimits.MaxRawStreamBytes))]
    [InlineData(nameof(PdfReadLimits.MaxIndirectObjects))]
    [InlineData(nameof(PdfReadLimits.MaxObjectCharacters))]
    [InlineData(nameof(PdfReadLimits.MaxTokensPerObject))]
    public void EditsAllowForTheObjectStreamsTheyWriteUnderTightReadLimits(string limitName) {
        byte[] source = HtmlConversionDocument.Parse("<h1>Plan</h1><p>Closing</p>")
            .ToPdf(new HtmlPdfExportOptions { PdfOptions = new PdfCreateOptions { TaggedStructureMode = PdfTaggedStructureMode.None } })
            .ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });
        int smallest = 1, high = 1 << 20;
        while (smallest < high) {
            int middle = (smallest + high) / 2;
            try { Open(source, middle); high = middle; } catch (OfficeLimitExceededException) { smallest = middle + 1; }
        }
        PdfDocument document = PdfDocument.Load(source, new PdfLoadOptions { Limits = Create(smallest) });

        byte[] merged = document.Edited(copy => copy.Append([document, document, document])).ToBytes();
        AssertForm(merged, "1.7", PdfFileForm.ObjectStreams);

        // Text that does not compress makes the object streams grow in every form.
        var random = new Random(17);
        PdfDocument annotated = document;
        for (int note = 0; note < 8; note++) {
            string contents = new(Enumerable.Range(0, smallest / 4 + 100).Select(_ => (char)random.Next('a', 'z')).ToArray());
            annotated = annotated.Annotations.Add(new PdfAnnotationCreateOptions { Contents = contents }).ToDocument();
        }
        Assert.Throws<OfficeLimitExceededException>(() => Open(annotated.ToBytes(), smallest));
        Assert.Equal(document.Inspect().PageCount * 2, annotated.Edited(copy => copy.Append(annotated)).Inspect().PageCount);

        PdfReadLimits Create(int limit) => limitName switch {
            nameof(PdfReadLimits.MaxDecodedStreamBytes) => new PdfReadLimits { MaxDecodedStreamBytes = limit },
            nameof(PdfReadLimits.MaxTotalDecodedStreamBytes) => new PdfReadLimits { MaxTotalDecodedStreamBytes = limit },
            nameof(PdfReadLimits.MaxRawStreamBytes) => new PdfReadLimits { MaxRawStreamBytes = limit },
            nameof(PdfReadLimits.MaxObjectCharacters) => new PdfReadLimits { MaxObjectCharacters = limit },
            nameof(PdfReadLimits.MaxTokensPerObject) => new PdfReadLimits { MaxTokensPerObject = limit },
            _ => new PdfReadLimits { MaxIndirectObjects = limit }
        };

        void Open(byte[] pdf, int limit) => PdfDocument.Load(pdf, new PdfLoadOptions { Limits = Create(limit) }).Inspect();
    }

    private static byte[] CreateSource(PdfFileVersion version, Action<PdfCreateOptions>? configure = null) {
        string rows = string.Concat(Enumerable.Range(1, 60).Select(row => $"<tr><td>Row {row}</td><td><a href='https://example.com/terms#{row}'>Terms</a></td></tr>"));
        var options = new PdfCreateOptions { FileVersion = version, TaggedStructureMode = PdfTaggedStructureMode.None };
        configure?.Invoke(options);
        return HtmlConversionDocument.Parse("<!doctype html><html lang='en'><head><title>Confidential report</title></head><body><h1>Confidential plan</h1><p>Confidential amount</p>"
                + $"<table style='break-before:page'>{rows}</table><p>Closing</p></body></html>")
            .ToPdf(new HtmlPdfExportOptions { PdfOptions = options })
            .ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });
    }

    private static void AssertForm(byte[] pdf, string version, PdfFileForm form) {
        PdfDocumentInfo info = PdfDocument.Load(pdf).Inspect();
        Assert.Equal(version, info.HeaderVersion);
        Assert.Equal((form != PdfFileForm.ClassicTable, form == PdfFileForm.ObjectStreams), (info.Security.HasXrefStreams, info.Security.HasObjectStreams));
        using PigDocument independent = PigDocument.Open(pdf);
        Assert.Equal(info.PageCount, independent.NumberOfPages);
        Assert.Contains("Closing", ReadWords(independent), StringComparison.Ordinal);
    }

    private static string ReadWords(PigDocument document) =>
        string.Join(" ", document.GetPages().SelectMany(page => page.GetWords()).Select(word => word.Text));
}
