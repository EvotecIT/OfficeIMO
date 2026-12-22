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
        if (edit == "redaction") Assert.DoesNotContain("Confidential", PdfSyntaxText.Read(compact), StringComparison.Ordinal);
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
            // The links are in object streams, so finding one in the bytes would mean an unencrypted object.
            Assert.DoesNotContain("https://example.com/terms", Encoding.GetEncoding(28591).GetString(edited), StringComparison.Ordinal);
            using PigDocument independent = PigDocument.Open(edited, new UglyToad.PdfPig.ParsingOptions { Password = "open" });
            Assert.Equal(info.PageCount, independent.NumberOfPages);
            Assert.Contains("Closing", ReadWords(independent), StringComparison.Ordinal);
        }
    }

    [Fact]
    public void EditsAllowForTheObjectStreamsTheyWriteUnderTightReadLimits() {
        byte[] source = HtmlConversionDocument.Parse("<h1>Plan</h1><p>Closing</p>")
            .ToPdf(new HtmlPdfExportOptions { PdfOptions = new PdfCreateOptions { TaggedStructureMode = PdfTaggedStructureMode.None } })
            .ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });
        int decoded = FindSmallestLimit(limit => new PdfReadLimits { MaxDecodedStreamBytes = limit });
        int objects = FindSmallestLimit(limit => new PdfReadLimits { MaxIndirectObjects = limit });
        PdfDocument document = PdfDocument.Load(source, new PdfLoadOptions { Limits = new PdfReadLimits { MaxDecodedStreamBytes = decoded, MaxIndirectObjects = objects } });

        byte[] merged = document.Edited(copy => copy.Append([document, document, document])).ToBytes();
        AssertForm(merged, "1.7", PdfFileForm.ObjectStreams);
        Assert.Throws<OfficeLimitExceededException>(() => Open(merged, new PdfReadLimits { MaxDecodedStreamBytes = decoded }));

        PdfDocument annotated = document;
        for (int note = 0; note < 8; note++) annotated = annotated.Annotations.Add(new PdfAnnotationCreateOptions { Contents = new string('n', decoded / 4) }).ToDocument();
        Assert.Throws<OfficeLimitExceededException>(() => Open(annotated.ToBytes(), new PdfReadLimits { MaxDecodedStreamBytes = decoded }));

        static void Open(byte[] pdf, PdfReadLimits limits) => PdfDocument.Load(pdf, new PdfLoadOptions { Limits = limits }).Inspect();

        int FindSmallestLimit(Func<int, PdfReadLimits> create) {
            int low = 1, high = 1 << 20;
            while (low < high) {
                int middle = (low + high) / 2;
                try { Open(source, create(middle)); high = middle; } catch (OfficeLimitExceededException) { low = middle + 1; }
            }
            return low;
        }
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
