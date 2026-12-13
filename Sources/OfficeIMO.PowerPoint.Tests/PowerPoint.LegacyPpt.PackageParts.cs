using OfficeIMO.PowerPoint.OpenXml;
using OfficeIMO.Core.Internal.OpenXml;
using System.Text;
using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.LegacyPpt;
using OfficeIMO.PowerPoint.LegacyPpt.Capabilities;
using Xunit;
using P = DocumentFormat.OpenXml.Presentation;

namespace OfficeIMO.Tests {
    public partial class PowerPointLegacyPptTests {
        [Fact]
        public void NativeWriter_BlocksUnrepresentablePackagePartsAndRelationships() {
            using PowerPointDocument presentation =
                PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide();
            slide.AddTextBox("Package preflight");
            PowerPointPartRef main = presentation.PresentationPartRef;
            AddFixtureCustomXml(presentation, "<root><value>42</value></root>");
            AddFixtureXml(main, "/ppt/test/unknown.xml", "urn:officeimo:test:relationship",
                "application/vnd.officeimo.test+xml", "<test />");
            presentation.EditablePackage!.CreateBinaryPart("/ppt/embeddings/opaque.bin",
                "application/vnd.openxmlformats-officedocument.oleObject", new byte[] { 1, 2, 3, 4 });
            presentation.EditablePackage.AddRelationship(slide.PartRef.Name,
                OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "oleObject", "/ppt/embeddings/opaque.bin");
            presentation.EditablePackage.AddRelationship(main.Name, "urn:officeimo:test:external",
                "https://example.invalid/data", external: true);

            LegacyPptWritePreflightReport report =
                presentation.AnalyzeLegacyPptWrite();

            Assert.Contains(report.Findings, finding =>
                finding.Feature == LegacyPptFeature.CustomXml
                && finding.Code == "ppt-write-custom-xml");
            Assert.Contains(report.Findings, finding =>
                finding.Code == "ppt-write-extended-part");
            Assert.Contains(report.Findings, finding =>
                finding.Code == "ppt-write-embedded-package");
            Assert.Contains(report.Findings, finding =>
                finding.Code == "ppt-write-external-relationship");
            Assert.Throws<OfficeConversionException>(() =>
                presentation.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt }));
        }

        [Fact]
        public void ImportedPresentation_CustomXmlBypassesNeitherPreservationPath() {
            byte[] sourceBytes;
            using (PowerPointDocument source =
                    PowerPointDocument.Create()) {
                source.AddSlide().AddTextBox("Imported package preflight");
                sourceBytes = source.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }

            using var input = new MemoryStream(sourceBytes);
            using PowerPointDocument imported =
                PowerPointDocument.Load(input);
            AddFixtureCustomXml(imported, "<imported />");

            LegacyPptWritePreflightReport report =
                imported.AnalyzeLegacyPptWrite();

            Assert.Contains(report.Findings, finding =>
                finding.Code == "ppt-write-custom-xml");
            Assert.Throws<OfficeConversionException>(() =>
                imported.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt }));
        }

        [Fact]
        public void NativeWriter_ClassifiesAdvancedExtendedParts() {
            using PowerPointDocument presentation =
                PowerPointDocument.Create();
            presentation.AddSlide().AddTextBox("Extended part preflight");
            PowerPointPartRef main = presentation.PresentationPartRef;
            AddFixtureXml(main, "/ppt/test/activex.xml", "http://schemas.microsoft.com/office/2006/relationships/activeXControl",
                "application/vnd.ms-office.activeX+xml", "<ax:ocx xmlns:ax='urn:active-x' />");
            AddFixtureXml(main, "/ppt/test/web.xml", "http://schemas.microsoft.com/office/2011/relationships/webextension",
                "application/vnd.ms-office.webextension+xml", "<we:webextension xmlns:we='urn:web-extension' />");
            presentation.EditablePackage!.CreateBinaryPart("/ppt/test/opaque-vba.bin",
                "application/vnd.ms-office.vbaProject", new byte[] { 5, 6, 7, 8 });
            presentation.EditablePackage.AddRelationship(main.Name,
                "urn:officeimo:test:opaque-vba", "/ppt/test/opaque-vba.bin");

            LegacyPptWritePreflightReport report =
                presentation.AnalyzeLegacyPptWrite();

            Assert.Contains(report.Findings, finding =>
                finding.Feature == LegacyPptFeature.ActiveX
                && finding.Code == "ppt-write-activex");
            Assert.Contains(report.Findings, finding =>
                finding.Feature == LegacyPptFeature.UnknownRecordsAndStreams
                && finding.Code == "ppt-write-web-extension");
            Assert.Contains(report.Findings, finding =>
                finding.Feature == LegacyPptFeature.VbaProjects
                && finding.Code == "ppt-write-vba-extended-part");
            Assert.DoesNotContain(report.Findings, finding =>
                finding.Code == "ppt-write-extended-part");
        }

        [Fact]
        public void NativeWriter_BlocksTypedPartsAndPackageRootRelationships() {
            using PowerPointDocument presentation =
                PowerPointDocument.Create();
            presentation.AddSlide().AddTextBox("Typed package preflight");

            const string ribbonPath = "/customUI/customUI.xml";
            presentation.EditablePackage!.CreateBinaryPart(ribbonPath, "application/xml",
                Encoding.UTF8.GetBytes("<customUI xmlns='http://schemas.microsoft.com/office/2006/01/customui' />"));
            presentation.EditablePackage.AddRelationship(null,
                "http://schemas.microsoft.com/office/2006/relationships/ui/extensibility", ribbonPath);
            presentation.EditablePackage.AddRelationship(null, "urn:officeimo:test:package-external",
                "https://example.invalid/package-data", external: true);

            LegacyPptWritePreflightReport report =
                presentation.AnalyzeLegacyPptWrite();

            Assert.Contains(report.Findings, finding =>
                finding.Code == "ppt-write-package-part");
            Assert.Contains(report.Findings, finding =>
                finding.Code == "ppt-write-external-relationship");
            Assert.Throws<OfficeConversionException>(() =>
                presentation.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt }));
        }

        [Fact]
        public void NativeWriter_RecognizesMappedOleObjectInsideGroup() {
            using PowerPointDocument presentation =
                PowerPointDocument.Create();
            PowerPointSlide slide = presentation.AddSlide();
            byte[] storageBytes = CreateOleTestStorage("Grouped OLE");
            using var storage = new MemoryStream(storageBytes,
                writable: false);
            PowerPointOleObject ole = slide.AddOleObject(storage, "Package",
                OfficeIMO.OfficeLength.Emus(100000L), OfficeIMO.OfficeLength.Emus(100000L), OfficeIMO.OfficeLength.Emus(1000000L), OfficeIMO.OfficeLength.Emus(600000L));
            PowerPointAutoShape marker = slide.AddRectangle(
                OfficeIMO.OfficeLength.Emus(1200000L), OfficeIMO.OfficeLength.Emus(100000L), OfficeIMO.OfficeLength.Emus(600000L), OfficeIMO.OfficeLength.Emus(600000L));
            slide.GroupShapes(new PowerPointShape[] { ole, marker },
                "Grouped OLE");

            LegacyPptWritePreflightReport report =
                presentation.AnalyzeLegacyPptWrite();

            Assert.DoesNotContain(report.Findings, finding =>
                finding.Code == "ppt-write-embedded-package");
            Assert.True(report.CanWrite,
                string.Join(Environment.NewLine, report.Findings));
            Assert.NotEmpty(presentation.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt }));
        }

        [Fact]
        public void GroupProjection_MapsAnimationsPastOmittedOleChildren() {
            byte[] bytes;
            using (PowerPointDocument presentation =
                   PowerPointDocument.Create()) {
                PowerPointSlide slide = presentation.AddSlide();
                byte[] storageBytes = CreateOleTestStorage(
                    "Animated group OLE");
                using var storage = new MemoryStream(storageBytes,
                    writable: false);
                PowerPointOleObject ole = slide.AddOleObject(storage,
                    "Package", OfficeIMO.OfficeLength.Emus(100000L), OfficeIMO.OfficeLength.Emus(100000L), OfficeIMO.OfficeLength.Emus(1000000L), OfficeIMO.OfficeLength.Emus(600000L));
                PowerPointAutoShape marker = slide.AddRectangle(
                    OfficeIMO.OfficeLength.Emus(1200000L), OfficeIMO.OfficeLength.Emus(100000L), OfficeIMO.OfficeLength.Emus(600000L), OfficeIMO.OfficeLength.Emus(600000L));
                PowerPointGroupShape group = slide.GroupShapes(
                    new PowerPointShape[] { ole, marker },
                    "Animated group");
                slide.AddClassicAnimation(marker,
                    PowerPointClassicAnimationEffect.Fade);
                Assert.Contains(slide.GetGroupChildren(group),
                    child => child.Id == marker.Id);
                bytes = presentation.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }

            using var input = new MemoryStream(bytes, writable: false);
            using PowerPointDocument projected =
                PowerPointDocument.Load(input);
            PowerPointSlide projectedSlide = Assert.Single(
                projected.Slides);
            PowerPointGroupShape projectedGroup = Assert.Single(
                projectedSlide.Shapes.OfType<PowerPointGroupShape>());
            PowerPointShape projectedMarker = Assert.Single(
                projectedSlide.GetGroupChildren(projectedGroup));
            PowerPointClassicAnimation animation = Assert.Single(
                projectedSlide.ClassicAnimations);
            Assert.Equal(projectedMarker.Id, animation.ShapeId);
            Assert.Empty(projected.ValidateWithSchema());
        }

        [Fact]
        public void OleCreationReservesBothShapeIdsBeforeAddingParts() {
            byte[] bytes;
            using (PowerPointDocument presentation =
                   PowerPointDocument.Create()) {
                PowerPointSlide slide = presentation.AddSlide();
                PowerPointAutoShape first = slide.AddRectangle(
                    OfficeIMO.OfficeLength.Emus(1000), OfficeIMO.OfficeLength.Emus(1000), OfficeIMO.OfficeLength.Emus(2000), OfficeIMO.OfficeLength.Emus(1000));
                PowerPointAutoShape second = slide.AddRectangle(
                    OfficeIMO.OfficeLength.Emus(4000), OfficeIMO.OfficeLength.Emus(1000), OfficeIMO.OfficeLength.Emus(2000), OfficeIMO.OfficeLength.Emus(1000));
                PowerPointGroupShape group = slide.GroupShapes(
                    new PowerPointShape[] { first, second });
                group.XmlElement.ContentDescendants(OfficeXmlNamespaces.PresentationML, "cNvPr").Last()
                    .SetUInt32Attribute("id", uint.MaxValue - 1U);
                bytes = presentation.ToBytes();
            }

            using var input = new MemoryStream(bytes, writable: false);
            using PowerPointDocument loaded =
                PowerPointDocument.Load(input);
            PowerPointSlide loadedSlide = Assert.Single(loaded.Slides);
            int partCount;
            using (var saved = PowerPointPackageFixture.Open(loaded)) {
                partCount = PowerPointPackageFixture.FindSlidePart(saved, loadedSlide).Parts.Count();
            }
            using var storage = new MemoryStream(
                CreateOleTestStorage("ID reservation"), writable: false);

            Assert.Throws<InvalidOperationException>(() => loadedSlide
                .AddOleObject(storage, "Package"));

            PowerPointPackageFixture.InspectSlide(loadedSlide, savedPart =>
                Assert.Equal(partCount, savedPart.Parts.Count()));
            PowerPointAutoShape finalShape = loadedSlide.AddRectangle(
                OfficeIMO.OfficeLength.Emus(7000), OfficeIMO.OfficeLength.Emus(1000), OfficeIMO.OfficeLength.Emus(2000), OfficeIMO.OfficeLength.Emus(1000));
            Assert.Equal(uint.MaxValue, finalShape.Id);
        }

        [Fact]
        public void NativeWriter_ReportsOpenXmlSignatureBeforeMutationPolicyRuns() {
            using var input = new MemoryStream();
            using (PowerPointDocument source = PowerPointDocument.Create()) {
                source.AddSlide().AddTextBox("Signed package preflight");
                source.Save(input);
            }
            input.Position = 0;
            using (PresentationDocument fixture = PresentationDocument.Open(input, isEditable: true)) {
                DigitalSignatureOriginPart origin = fixture.AddDigitalSignatureOriginPart();
                XmlSignaturePart signature = origin.AddNewPart<XmlSignaturePart>();
                Feed(signature, "<Signature xmlns=\"http://www.w3.org/2000/09/xmldsig#\" />");
            }
            input.Position = 0;
            using var presentation = PowerPointDocument.Load(input);

            LegacyPptWritePreflightReport report =
                presentation.AnalyzeLegacyPptWrite();

            Assert.Contains(report.Findings, finding =>
                finding.Feature == LegacyPptFeature.DigitalSignatures
                && finding.Code == "ppt-write-openxml-signature");
            Assert.Throws<PowerPointSignedDocumentMutationException>(() =>
                presentation.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt }));

            byte[] bytes = presentation.ToBytes(new PowerPointSaveOptions {
                Format = PowerPointFileFormat.Ppt,
                SignatureMutationPolicy = OfficeSignatureMutationPolicy.RemoveInvalidatedSignatures
            });
            Assert.NotEmpty(bytes);
            Assert.False(presentation.InspectSignatures().HasSignatureMetadata);
        }

        private static void Feed(OpenXmlPart part, string xml) =>
            Feed(part, Encoding.UTF8.GetBytes(xml));

        private static void Feed(OpenXmlPart part, byte[] bytes) {
            using var stream = new MemoryStream(bytes, writable: false);
            part.FeedData(stream);
        }
    }
}
