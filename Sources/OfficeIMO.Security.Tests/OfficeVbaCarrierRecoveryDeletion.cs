using System.IO.Packaging;
using System.Reflection;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Core.Internal;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word;

namespace OfficeIMO.Security.Tests {
    public sealed partial class OfficeVbaCarrierRecoveryTests {
        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void RecoveryRejectsLoadedMediaRelationshipsBeforeCloningOrMutation(bool nested) {
            OfficeVbaProject project = OfficeVbaProject.Create(); project.AddModule("Helpers", "'original");
            byte[] original = project.Write().GetBytes();
            using MemoryStream storage = new MemoryStream();
            Uri sourceUri;
            using (WordprocessingDocument document = WordprocessingDocument.Create(storage, WordprocessingDocumentType.MacroEnabledDocument)) {
                MainDocumentPart main = document.AddMainDocumentPart();
                main.Document = new DocumentFormat.OpenXml.Wordprocessing.Document(new DocumentFormat.OpenXml.Wordprocessing.Body());
                VbaProjectPart part = main.AddNewPart<VbaProjectPart>();
                using (MemoryStream input = new MemoryStream(original)) part.FeedData(input);
                OpenXmlPart source = part;
                if (nested) {
                    source = part.AddExtendedPart("urn:officeimo:opaque", "application/octet-stream", "bin", "opaque");
                    using MemoryStream input = new MemoryStream(new byte[] { 1 }); source.FeedData(input);
                }
                sourceUri = source.Uri;
            }
            storage.Position = 0;
            using (Package package = Package.Open(storage, FileMode.Open, FileAccess.ReadWrite)) {
                Uri mediaUri = new Uri("/word/media/recovery.bin", UriKind.Relative);
                PackagePart media = package.CreatePart(mediaUri, "application/octet-stream");
                using (Stream output = media.GetStream()) output.Write(new byte[128], 0, 128);
                package.GetPart(sourceUri).CreateRelationship(PackUriHelper.GetRelativeUri(sourceUri, mediaUri), TargetMode.Internal,
                    "http://schemas.microsoft.com/office/2007/relationships/media", "media");
            }
            storage.Position = 0;
            using WordprocessingDocument loaded = WordprocessingDocument.Open(storage, true);
            VbaProjectPart previous = loaded.MainDocumentPart!.VbaProjectPart!;
            OpenXmlPart referenced = nested ? previous.GetPartById("opaque") : previous;
            Assert.Single(referenced.DataPartReferenceRelationships);
            project.SetModuleSource("Helpers", "'replacement");
            Assert.Throws<InvalidDataException>(() => OfficeVbaProjectPartEditor.Apply(loaded.MainDocumentPart, previous, project.Write().GetBytes(),
                new OfficeVbaWriteOptions { MaximumRecoveryBytes = original.Length + (nested ? 1 : 0) }, out _));
            Assert.Equal(original, OfficeVbaProjectPartEditor.Read(previous, original.Length));
            Assert.Single(referenced.DataPartReferenceRelationships);
        }

        [Fact]
        public void NewCarrierCleanupFailureReportsBothStorageFailures() {
            using RecoveryPackage storage = new RecoveryPackage();
            using WordprocessingDocument document = WordprocessingDocument.Create(storage, WordprocessingDocumentType.MacroEnabledDocument);
            MainDocumentPart main = document.AddMainDocumentPart();
            OfficeVbaProject project = OfficeVbaProject.Create(); project.AddModule("Helpers", "'source");
            storage.FailPayloadWrite = true; storage.FailProjectDelete = true;
            AggregateException failure = Assert.Throws<AggregateException>(() => OfficeVbaProjectPartEditor.Apply(main, null,
                project.Write().GetBytes(), new OfficeVbaWriteOptions(), out _));
            Assert.Equal(2, failure.InnerExceptions.Count);
            Assert.All(failure.InnerExceptions, exception => Assert.IsType<IOException>(exception));
            Assert.Contains("Discard this document instance", failure.Message);
        }
    }
}
