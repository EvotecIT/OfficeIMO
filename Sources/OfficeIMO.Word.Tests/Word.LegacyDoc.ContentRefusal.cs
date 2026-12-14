using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    [Theory]
    [InlineData(OfficeLossPolicy.Fail)]
    [InlineData(OfficeLossPolicy.Report)]
    public void LegacyDoc_ContentTheWriterCannotHoldRefusesTheSaveUnderEveryLossPolicy(OfficeLossPolicy lossPolicy) {
        using WordDocument document = WordDocument.Create();
        WordTableStyleDetails style = document.AddTable(1, 1).StyleDetails!;
        style.CellSpacing = global::OfficeIMO.OfficeLength.Points(6);
        style.ShadingFillColor = OfficeColor.Parse("80C0FF");
        byte[] existing = { 1, 2, 3 };
        string path = Path.Combine(Path.GetTempPath(), "OfficeIMO-refusal-" + Guid.NewGuid().ToString("N") + ".doc");
        File.WriteAllBytes(path, existing);
        try {
            var options = new WordSaveOptions { LossPolicy = lossPolicy };
            OfficeConversionException fileRefusal = Assert.Throws<OfficeConversionException>(() => document.Save(path, options));
            Assert.Equal(existing, File.ReadAllBytes(path));

            using var stream = new MemoryStream(existing.ToArray());
            OfficeConversionException streamRefusal = Assert.Throws<OfficeConversionException>(() =>
                document.Save(stream, new WordSaveOptions { Format = WordFileFormat.Doc, LossPolicy = lossPolicy }));
            Assert.Equal(existing, stream.ToArray());

            foreach (OfficeConversionException refusal in new[] { fileRefusal, streamRefusal }) {
                OfficeDiagnostic diagnostic = Assert.Single(refusal.Report.Diagnostics);
                Assert.Equal("doc-write-unsupported-content", diagnostic.Code);
                Assert.Equal(OfficeDiagnosticSeverity.Error, diagnostic.Severity);
                NotSupportedException cause = Assert.IsType<NotSupportedException>(refusal.InnerException);
                Assert.Equal(cause.Message, diagnostic.Message);
                Assert.Contains("table gap shading", diagnostic.Message);
            }
        } finally {
            File.Delete(path);
        }
    }
}
