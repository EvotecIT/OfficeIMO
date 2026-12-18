using System.Text;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.PowerPoint.Legacy;
using OfficeIMO.PowerPoint.OpenXml;
using DocumentFormat.OpenXml.CustomProperties;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.VariantTypes;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.LegacyPpt;
using OfficeIMO.PowerPoint.LegacyPpt.Internal;
using Xunit;

namespace OfficeIMO.Tests {
    public class PowerPointLegacyPptPropertyTests {
        private const string SummaryInformationStream =
            "\u0005SummaryInformation";
        private const string DocumentSummaryInformationStream =
            "\u0005DocumentSummaryInformation";
        private static readonly Guid SummaryInformationFormatId = new(
            "F29F85E0-4FF9-1068-AB91-08002B27B3D9");

        [Fact]
        public void NativeWriter_RoundTripsOleBuiltInAndCustomProperties() {
            DateTime created = new DateTime(2025, 2, 3, 4, 5, 6,
                DateTimeKind.Utc);
            using PowerPointDocument presentation =
                PowerPointDocument.Create();
            presentation.AddSlide();
            presentation.Properties.Title = "Binary metadata";
            presentation.Properties.Subject = "OLE property sets";
            presentation.Properties.Author = "OfficeIMO";
            presentation.Properties.Keywords = "ppt,metadata";
            presentation.Properties.Description = "Round trip";
            presentation.Properties.Category = "Testing";
            presentation.Properties.Created = created;
            presentation.Properties.Modified = created.AddHours(1);
            presentation.ApplicationProperties.Application =
                "OfficeIMO.PowerPoint";
            presentation.ApplicationProperties.TotalTime = "42";
            presentation.ApplicationProperties.Company = "Evotec";
            presentation.ApplicationProperties.Manager = "Automation";
            AddCustomTextProperty(presentation, "ReleaseStatus", "Ready");

            PptWritePreflightReport preflight = presentation
                .AnalyzeLegacyPptWrite();
            Assert.True(preflight.CanWrite,
                string.Join(Environment.NewLine, preflight.Findings));
            byte[] bytes = presentation.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            LegacyPptDocument binary = LegacyPptDocument.Load(bytes);

            IReadOnlyDictionary<string, byte[]> streams = binary.Package
                .CopyCompoundStreams();
            Assert.Contains(SummaryInformationStream, streams.Keys);
            Assert.Contains(DocumentSummaryInformationStream, streams.Keys);

            using var input = new MemoryStream(bytes);
            using PowerPointDocument reopened =
                PowerPointDocument.Load(input);
            Assert.Equal("Binary metadata",
                reopened.Properties.Title);
            Assert.Equal("OLE property sets",
                reopened.Properties.Subject);
            Assert.Equal("OfficeIMO",
                reopened.Properties.Author);
            Assert.Equal("ppt,metadata",
                reopened.Properties.Keywords);
            Assert.Equal("Round trip",
                reopened.Properties.Description);
            Assert.Equal("Testing",
                reopened.Properties.Category);
            Assert.Equal(created,
                reopened.Properties.Created?.ToUniversalTime());
            Assert.Equal(created.AddHours(1),
                reopened.Properties.Modified?.ToUniversalTime());
            Assert.Equal("OfficeIMO.PowerPoint",
                reopened.ApplicationProperties.Application);
            Assert.Equal("42", reopened.ApplicationProperties.TotalTime);
            Assert.Equal("Evotec",
                reopened.ApplicationProperties.Company);
            Assert.Equal("Automation",
                reopened.ApplicationProperties.Manager);
            CustomDocumentProperty custom = ReadNativeProperty(reopened);
            Assert.Equal("ReleaseStatus", custom.Name!.Value);
            Assert.Equal("Ready", custom.VTLPWSTR!.Text);
            Assert.Empty(reopened.ValidateWithSchema());
        }

        [Fact]
        public void NativeWriter_PreservesFloatCustomPropertyVariant() {
            using PowerPointDocument presentation =
                PowerPointDocument.Create();
            presentation.AddSlide();
            AddFixtureProperty(presentation, new CustomDocumentProperty(
                new VTFloat("1.25")) {
                FormatId = "{D5CDD505-2E9C-101B-9397-08002B2CF9AE}",
                PropertyId = 2,
                Name = "SinglePrecision"
            });

            byte[] bytes = presentation.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });

            using var input = new MemoryStream(bytes, writable: false);
            using PowerPointDocument reopened =
                PowerPointDocument.Load(input);
            CustomDocumentProperty custom = ReadNativeProperty(reopened);
            Assert.Equal("1.25", custom.VTFloat?.Text);
            Assert.Null(custom.VTDouble);
            Assert.Empty(reopened.ValidateWithSchema());
        }

        [Fact]
        public void ReadOnlyImport_ProjectsOlePropertiesBeforeOpeningPackage() {
            DateTime createdAt = new DateTime(2025, 6, 7, 8, 9, 10,
                DateTimeKind.Utc);
            byte[] bytes;
            using (PowerPointDocument created =
                   PowerPointDocument.Create()) {
                created.AddSlide(PowerPointSlideLayoutType.Blank).AddTextBox("Read-only binary import");
                created.Properties.Title =
                    "Read-only metadata";
                created.Properties.Created = createdAt;
                created.Properties.Modified =
                    createdAt.AddMinutes(5);
                bytes = created.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }

            using var input = new MemoryStream(bytes, writable: false);
            using PowerPointDocument reopened =
                PowerPointDocument.Load(input, new PowerPointLoadOptions {
                    AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly
                });

            Assert.Equal(OfficeIMO.OfficeDocumentAccessMode.ReadOnly,
                reopened.AccessMode);
            Assert.Equal(PowerPointFileFormat.Ppt, reopened.SourceFormat);
            Assert.Equal("Read-only metadata",
                reopened.Properties.Title);
            Assert.Equal(createdAt,
                reopened.Properties.Created);
            Assert.Equal(createdAt.AddMinutes(5),
                reopened.Properties.Modified);
            Assert.Contains(reopened.Slides[0].TextBoxes,
                textBox => textBox.Text == "Read-only binary import");
        }

        [Fact]
        public void ImportedPropertyEdits_RewriteOnlyPropertySetStreams() {
            byte[] sourceBytes;
            using (PowerPointDocument created =
                   PowerPointDocument.Create()) {
                created.AddSlide();
                created.Properties.Title = "Original";
                created.Properties.Category = "Draft";
                created.ApplicationProperties.Company = "Before";
                AddCustomTextProperty(created, "ReleaseStatus", "Pending");
                sourceBytes = created.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }
            LegacyPptDocument original = LegacyPptDocument.Load(
                sourceBytes);

            using var input = new MemoryStream(sourceBytes);
            using PowerPointDocument imported =
                PowerPointDocument.Load(input);
            imported.Properties.Title = "Edited";
            imported.Properties.Category = "Published";
            imported.ApplicationProperties.Company = "After";
            PowerPointPartRef propertyPart = FixtureProperties(imported);
            propertyPart.Root.Child(OfficeXmlNamespaces.CustomProperties, "property").FirstChild.SetInnerText("Ready");
            propertyPart.MarkEdited();

            PptWritePreflightReport preflight = imported
                .AnalyzeLegacyPptWrite();
            Assert.True(preflight.CanWrite,
                string.Join(Environment.NewLine, preflight.Findings));
            byte[] savedBytes = imported.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            LegacyPptDocument saved = LegacyPptDocument.Load(savedBytes);

            Assert.Equal(original.Package.DocumentStream,
                saved.Package.DocumentStream);
            Assert.Equal(original.Package.CurrentUserStream,
                saved.Package.CurrentUserStream);
            Assert.Equal(original.Package.UserEdits.Count,
                saved.Package.UserEdits.Count);
            IReadOnlyDictionary<string, byte[]> originalStreams = original
                .Package.CopyCompoundStreams();
            IReadOnlyDictionary<string, byte[]> savedStreams = saved.Package
                .CopyCompoundStreams();
            Assert.NotEqual(originalStreams[SummaryInformationStream],
                savedStreams[SummaryInformationStream]);
            Assert.NotEqual(originalStreams[DocumentSummaryInformationStream],
                savedStreams[DocumentSummaryInformationStream]);

            using var reopenedInput = new MemoryStream(savedBytes);
            using PowerPointDocument reopened =
                PowerPointDocument.Load(reopenedInput);
            Assert.Equal("Edited", reopened.Properties.Title);
            Assert.Equal("Published",
                reopened.Properties.Category);
            Assert.Equal("After", reopened.ApplicationProperties.Company);
            PowerPointPackageFixture.Inspect(reopened, savedPackage =>
                Assert.Equal("Ready", Assert.Single(savedPackage
                    .CustomFilePropertiesPart!.Properties!
                    .Elements<CustomDocumentProperty>()).VTLPWSTR!.Text));
            Assert.Empty(reopened.ValidateWithSchema());
        }

        [Fact]
        public void ImportedPropertyEdit_WithDelimiterCollisionIsPersisted() {
            byte[] sourceBytes;
            using (PowerPointDocument created =
                   PowerPointDocument.Create()) {
                created.AddSlide();
                created.Properties.Author = "a|b";
                created.Properties.Title = "c";
                sourceBytes = created.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }

            byte[] savedBytes;
            using (var input = new MemoryStream(sourceBytes))
            using (PowerPointDocument imported =
                   PowerPointDocument.Load(input)) {
                imported.Properties.Author = "a";
                imported.Properties.Title = "b|c";
                savedBytes = imported.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }

            Assert.NotEqual(sourceBytes, savedBytes);
            using var reopenedInput = new MemoryStream(savedBytes);
            using PowerPointDocument reopened =
                PowerPointDocument.Load(reopenedInput);
            Assert.Equal("a", reopened.Properties.Author);
            Assert.Equal("b|c", reopened.Properties.Title);
        }

        [Fact]
        public void ImportedUnknownProperty_IsPreservedForUnrelatedEditsAndBlocksMetadataLoss() {
            byte[] sourceBytes;
            using (PowerPointDocument created =
                   PowerPointDocument.Create()) {
                created.AddSlide(PowerPointSlideLayoutType.Blank).AddTextBox("Property guard");
                sourceBytes = created.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }
            LegacyPptDocument source = LegacyPptDocument.Load(
                sourceBytes);
            byte[] unknownSummary = CreateSummaryWithUnknownProperty();
            byte[] guardedBytes = source.Package.RewriteCompoundStreams(
                new Dictionary<string, byte[]>(
                    StringComparer.OrdinalIgnoreCase) {
                    [SummaryInformationStream] = unknownSummary
                });

            using (var input = new MemoryStream(guardedBytes))
            using (PowerPointDocument imported =
                   PowerPointDocument.Load(input)) {
                imported.Slides[0].TextBoxes.Single(textBox =>
                    textBox.Text == "Property guard").Left+= OfficeIMO.OfficeLength.Emus(15875L);
                PptWritePreflightReport preflight = imported
                    .AnalyzeLegacyPptWrite();
                Assert.True(preflight.CanWrite,
                    string.Join(Environment.NewLine, preflight.Findings));
                LegacyPptDocument saved = LegacyPptDocument.Load(
                    imported.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt }));
                Assert.Equal(unknownSummary, saved.Package
                    .CopyCompoundStreams()[SummaryInformationStream]);
            }

            using var guardedInput = new MemoryStream(guardedBytes);
            using PowerPointDocument metadataEdit =
                PowerPointDocument.Load(guardedInput);
            metadataEdit.Properties.Title = "Would lose data";

            PptWritePreflightReport blocked = metadataEdit
                .AnalyzeLegacyPptWrite();
            Assert.False(blocked.CanWrite);
            Assert.Contains(blocked.Findings, finding =>
                finding.Code == "ppt-write-import-loss");
        }

        private static void AddCustomTextProperty(
            PowerPointDocument presentation, string name, string value) {
            AddFixtureProperty(presentation, new CustomDocumentProperty(new VTLPWSTR(value)) {
                FormatId = "{D5CDD505-2E9C-101B-9397-08002B2CF9AE}",
                PropertyId = 2,
                Name = name
            });
        }

        private const string CustomPropertyType = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "custom-properties";

        private static PowerPointPartRef FixtureProperties(PowerPointDocument document) {
            OfficeXmlTree tree = document.ReadablePackage!.GetRelationships(null);
            var root = new OfficeXmlNode(tree, tree.Root);
            OfficeXmlNode edge = root.Children(OfficeXmlNamespaces.PackageRelationships, "Relationship").ToList()
                .FirstOrDefault(item => item.Attribute("Type") == CustomPropertyType);
            string? part = OfficeOpcPartNames.ResolveRelationshipTarget("/_rels/.rels", edge.Attribute("Target"));
            return part == null ? default : PowerPointPartRef.Package(document, part);
        }

        private static CustomDocumentProperty ReadNativeProperty(PowerPointDocument document) {
            using var package = PowerPointPackageFixture.Open(document);
            return (CustomDocumentProperty)Assert.Single(package.CustomFilePropertiesPart!.Properties!
                .Elements<CustomDocumentProperty>()).CloneNode(true);
        }

        private static void AddFixtureProperty(PowerPointDocument document, CustomDocumentProperty property) {
            PowerPointPartRef part = FixtureProperties(document);
            if (part.IsNone) {
                const string name = "/docProps/custom.xml";
                document.EditablePackage!.CreateBinaryPart(name,
                    "application/vnd.openxmlformats-officedocument.custom-properties+xml",
                    Encoding.UTF8.GetBytes(new Properties(property).OuterXml));
                document.EditablePackage.AddRelationship(null, CustomPropertyType, name);
                document.PresentationPartRef.MarkEdited();
                return;
            }

            property.PropertyId = part.Root.Children(OfficeXmlNamespaces.CustomProperties, "property").ToList()
                .Select(item => item.Int32Attribute("pid") ?? 1).DefaultIfEmpty(1).Max() + 1;
            part.Root.Append(PowerPointPackageFixture.ReadNode(property));
            part.MarkEdited();
        }

        private static byte[] CreateSummaryWithUnknownProperty() {
            var properties = new List<(uint Id, byte[] Value)> {
                (1, CreateInt16Property(1200)),
                (2, CreateStringProperty("Guarded")),
                (99, CreateStringProperty("Opaque metadata"))
            };
            byte[] section = CreatePropertySection(properties);
            using var stream = new MemoryStream();
            WriteUInt16(stream, 0xFFFE);
            WriteUInt16(stream, 0);
            WriteUInt32(stream, 0);
            WriteBytes(stream, new byte[16]);
            WriteUInt32(stream, 1);
            WriteBytes(stream, SummaryInformationFormatId.ToByteArray());
            WriteUInt32(stream, 48);
            WriteBytes(stream, section);
            return stream.ToArray();
        }

        private static byte[] CreatePropertySection(
            IReadOnlyList<(uint Id, byte[] Value)> properties) {
            using var values = new MemoryStream();
            var offsets = new List<uint>();
            foreach ((uint _, byte[] value) in properties) {
                offsets.Add(checked((uint)(8 + properties.Count * 8
                    + values.Length)));
                WriteBytes(values, value);
                while (values.Length % 4 != 0) values.WriteByte(0);
            }
            using var stream = new MemoryStream();
            WriteUInt32(stream, checked((uint)(8 + properties.Count * 8
                + values.Length)));
            WriteUInt32(stream, checked((uint)properties.Count));
            for (int index = 0; index < properties.Count; index++) {
                WriteUInt32(stream, properties[index].Id);
                WriteUInt32(stream, offsets[index]);
            }
            WriteBytes(stream, values.ToArray());
            return stream.ToArray();
        }

        private static byte[] CreateInt16Property(short value) {
            using var stream = new MemoryStream();
            WriteUInt16(stream, 0x0002);
            WriteUInt16(stream, 0);
            WriteUInt16(stream, unchecked((ushort)value));
            WriteUInt16(stream, 0);
            return stream.ToArray();
        }

        private static byte[] CreateStringProperty(string value) {
            using var stream = new MemoryStream();
            WriteUInt16(stream, 0x001F);
            WriteUInt16(stream, 0);
            WriteUInt32(stream, checked((uint)(value.Length + 1)));
            WriteBytes(stream,
                System.Text.Encoding.Unicode.GetBytes(value + '\0'));
            while (stream.Length % 4 != 0) stream.WriteByte(0);
            return stream.ToArray();
        }

        private static void WriteUInt16(Stream stream, ushort value) {
            stream.WriteByte((byte)value);
            stream.WriteByte((byte)(value >> 8));
        }

        private static void WriteBytes(Stream stream, byte[] bytes) =>
            stream.Write(bytes, 0, bytes.Length);

        private static void WriteUInt32(Stream stream, uint value) {
            stream.WriteByte((byte)value);
            stream.WriteByte((byte)(value >> 8));
            stream.WriteByte((byte)(value >> 16));
            stream.WriteByte((byte)(value >> 24));
        }
    }
}
