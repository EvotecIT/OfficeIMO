using DocumentFormat.OpenXml.CustomProperties;
using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Theory]
        [InlineData(false, false)]
        [InlineData(true, false)]
        [InlineData(false, true)]
        [InlineData(true, true)]
        public void Save_retained_core_properties_preserve_subsequent_edits(bool standardWriter, bool fileSave) {
            using var stream = new MemoryStream();
            using var document = ExcelDocument.Create(stream);
            document.AddSheet("Report").Cell(1, 1).Value("Data");
            var properties = document.Properties;
            properties.Title = "Before save";
            var options = new ExcelSaveOptions { FastPackageWriter = !standardWriter };
            SaveRetainedMetadataFixture(document, stream, options, fileSave);

            properties.Title = "After save";
            Assert.Equal("After save", document.Properties.Title);
            SaveRetainedMetadataFixture(document, stream, options, fileSave);

            using var saved = SpreadsheetDocument.Open(stream, false);
            Assert.Equal("After save", saved.PackageProperties.Title);
        }

        [Theory]
        [InlineData(false, false)]
        [InlineData(true, false)]
        [InlineData(false, true)]
        [InlineData(true, true)]
        public void Save_retained_application_properties_preserve_subsequent_edits(bool standardWriter, bool fileSave) {
            using var stream = new MemoryStream();
            using var document = ExcelDocument.Create(stream);
            document.AddSheet("Report").Cell(1, 1).Value("Data");
            ExcelApplicationProperties properties = document.ApplicationProperties;
            properties.Company = "Before save";
            var options = new ExcelSaveOptions { FastPackageWriter = !standardWriter };
            SaveRetainedMetadataFixture(document, stream, options, fileSave);

            properties.Company = "After save";
            properties.Manager = "Report manager";
            properties.ApplicationName = "Metadata lifetime test";
            Assert.Equal("After save", document.ApplicationProperties.Company);
            SaveRetainedMetadataFixture(document, stream, options, fileSave);

            using var saved = SpreadsheetDocument.Open(stream, false);
            var metadata = saved.ExtendedFilePropertiesPart!.Properties!;
            Assert.Equal("After save", metadata.Company!.Text);
            Assert.Equal("Report manager", metadata.Manager!.Text);
            Assert.Equal("Metadata lifetime test", metadata.Application!.Text);
        }

        [Theory]
        [InlineData(false, false)]
        [InlineData(true, false)]
        [InlineData(false, true)]
        [InlineData(true, true)]
        public void Save_retained_custom_property_preserves_subsequent_edits(bool standardWriter, bool fileSave) {
            using var stream = new MemoryStream();
            using var document = ExcelDocument.Create(stream);
            document.AddSheet("Report").Cell(1, 1).Value("Data");
            OfficeCustomPropertyCollection properties = document.CustomProperties;
            properties.Set("Review", new OfficeCustomProperty("Before save"));
            var options = new ExcelSaveOptions { FastPackageWriter = !standardWriter };
            SaveRetainedMetadataFixture(document, stream, options, fileSave);

            properties.Set("Review", new OfficeCustomProperty("After save"));
            SaveRetainedMetadataFixture(document, stream, options, fileSave);

            using (var saved = SpreadsheetDocument.Open(stream, false)) {
                CustomDocumentProperty metadata = saved.CustomFilePropertiesPart!.Properties!
                    .Elements<CustomDocumentProperty>().Single(p => p.Name == "Review");
                Assert.Equal("After save", metadata.VTLPWSTR!.Text);
            }
            properties.Set("Review", new OfficeCustomProperty(true));
            SaveRetainedMetadataFixture(document, stream, options, fileSave);
            using var final = SpreadsheetDocument.Open(stream, false);
            Assert.Equal("true", final.CustomFilePropertiesPart!.Properties!
                .Elements<CustomDocumentProperty>().Single(p => p.Name == "Review").VTBool!.Text);
        }


        [Fact]
        public void Retained_property_wrappers_reject_access_after_document_disposal() {
            var document = ExcelDocument.Create();
            OfficeDocumentProperties core = document.Properties;
            ExcelApplicationProperties application = document.ApplicationProperties;
            document.Dispose();

            Assert.Throws<ObjectDisposedException>(() => core.Title);
            Assert.Throws<ObjectDisposedException>(() => core.Title = "Closed");
            Assert.Throws<ObjectDisposedException>(() => application.Company);
            Assert.Throws<ObjectDisposedException>(() => application.Company = "Closed");
        }

        private static void SaveRetainedMetadataFixture(ExcelDocument document, MemoryStream stream, ExcelSaveOptions options, bool fileSave) {
            if (!fileSave) {
                document.Save(stream, options);
                return;
            }
            string path = Path.Combine(Path.GetTempPath(), "OfficeIMO-RetainedMetadata-" + Guid.NewGuid().ToString("N") + ".xlsx");
            try {
                document.Save(path, options);
                stream.SetLength(0);
                using var saved = File.OpenRead(path);
                saved.CopyTo(stream);
                stream.Position = 0;
            } finally {
                if (File.Exists(path)) File.Delete(path);
            }
        }
    }
}
