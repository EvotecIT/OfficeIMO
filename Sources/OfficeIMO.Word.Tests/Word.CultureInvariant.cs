using System.Globalization;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Word {
        [Fact]
        public void NormalizeColor_IsCultureInvariant() {
            var current = CultureInfo.CurrentCulture;
            var currentUi = CultureInfo.CurrentUICulture;
            try {
                CultureInfo.CurrentCulture = new CultureInfo("tr-TR");
                CultureInfo.CurrentUICulture = new CultureInfo("tr-TR");

                var normalized = Helpers.NormalizeColor("AAEEDD");
                Assert.Equal("AAEEDD", normalized);
            } finally {
                CultureInfo.CurrentCulture = current;
                CultureInfo.CurrentUICulture = currentUi;
            }
        }

        [Fact]
        public void FieldCodes_AreWrittenAndRecognizedIndependentlyOfCulture() {
            var current = CultureInfo.CurrentCulture;
            var currentUi = CultureInfo.CurrentUICulture;
            try {
                CultureInfo.CurrentCulture = new CultureInfo("tr-TR");
                CultureInfo.CurrentUICulture = new CultureInfo("tr-TR");

                var fieldTypes = new WordFieldType?[] { WordFieldType.Title, WordFieldType.FileName, WordFieldType.Hyperlink, WordFieldType.If };
                byte[] saved;
                using (var document = WordDocument.Create()) {
                    document.AddField(WordFieldType.Title);
                    document.AddField(WordFieldType.FileName);
                    document.AddField(WordFieldType.Hyperlink, parameters: new List<string> { "\"https://example.com\"" });
                    document.AddField(WordFieldType.If, parameters: new List<string> { "1", "=", "1", "\"Yes\"", "\"No\"" });
                    saved = document.ToBytes();
                }

                using var reopened = WordDocument.Load(new MemoryStream(saved));
                Assert.Equal(fieldTypes, reopened.Fields.Select(field => field.FieldType).ToArray());
                Assert.Contains(reopened.Fields, field => field.Field.StartsWith(" TITLE ", StringComparison.Ordinal));
                Assert.Contains(reopened.Fields, field => field.Field.StartsWith(" HYPERLINK ", StringComparison.Ordinal));
            } finally {
                CultureInfo.CurrentCulture = current;
                CultureInfo.CurrentUICulture = currentUi;
            }
        }

        [Fact]
        public void WatermarkParsing_IsCultureInvariant() {
            var current = CultureInfo.CurrentCulture;
            var currentUi = CultureInfo.CurrentUICulture;
            try {
                CultureInfo.CurrentCulture = new CultureInfo("tr-TR");
                CultureInfo.CurrentUICulture = new CultureInfo("tr-TR");

                using var document = WordDocument.Create();
                document.AddParagraph("Section 0");
                _ = document.PageSetup.Header;
                var header = RequireSectionHeader(document, 0, HeaderFooterValues.Default);
                var watermark = header.AddWatermark(new WordWatermarkOptions { Text = "Watermark" });

                Assert.Equal(315, watermark.Rotation);

                watermark.Width = global::OfficeIMO.OfficeLength.Points(633.42);
                watermark.Height = global::OfficeIMO.OfficeLength.Points(158.34);
                watermark.HorizontalOffset = global::OfficeIMO.OfficeLength.Points(12.5);
                watermark.VerticalOffset = global::OfficeIMO.OfficeLength.Points(24.75);
                watermark.FontSize = global::OfficeIMO.OfficeLength.Points(72.25);

                Assert.Equal(global::OfficeIMO.OfficeLength.Points(633.42), watermark.Width);
                Assert.Equal(global::OfficeIMO.OfficeLength.Points(158.34), watermark.Height);
                Assert.Equal(global::OfficeIMO.OfficeLength.Points(12.5), watermark.HorizontalOffset);
                Assert.Equal(global::OfficeIMO.OfficeLength.Points(24.75), watermark.VerticalOffset);
                Assert.Equal(72.25, watermark.FontSize?.ToPoints());

                watermark.Rotation = 135;
                Assert.Equal(135, watermark.Rotation);
            } finally {
                CultureInfo.CurrentCulture = current;
                CultureInfo.CurrentUICulture = currentUi;
            }
        }
    }
}

