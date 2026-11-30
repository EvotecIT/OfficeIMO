using System.Buffers.Binary;
using System.IO.Compression;
using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.PowerPoint;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class PowerPointEmbeddedPayloadTests {
    private const string Slide = "/ppt/slides/slide1.xml";
    private const string PackagePart = "/ppt/embeddings/attached%20file.bin";
    private const string PayloadId = "rIdEmbeddedPackage";
    private const string PayloadIdentity = Slide + "#" + PayloadId;
    private const string RelationshipType = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "package";

    [Fact]
    public void OwnedInventoryKeepsTheSdkDescriptorAndIgnoresAnOrphanMentionedInAnExtension() {
        byte[] package = CreateFixture(128);
        using var baseline = PowerPointDocument.Load(new MemoryStream(package, writable: false));
        _ = baseline.OpenXmlDocument;
        OfficeEmbeddedPayloadInfo expected = Assert.Single(baseline.GetEmbeddedPayloads(includeSha256: true));
        using var presentation = PowerPointDocument.Load(new MemoryStream(package, writable: false));
        OfficeEmbeddedPayloadInfo actual = Assert.Single(presentation.GetEmbeddedPayloads(includeSha256: true));
        Assert.Equal(OfficeEmbeddedPayloadKind.EmbeddedPackage, actual.Kind);
        Assert.Equal(PayloadIdentity, actual.Id);
        Assert.Equal(expected.PartUri, actual.PartUri);
        Assert.Equal(expected.ContentType, actual.ContentType);
        Assert.Equal(expected.SuggestedFileName, actual.SuggestedFileName);
        Assert.Equal(expected.Length, actual.Length);
        Assert.Equal(expected.Sha256, actual.Sha256);
        Assert.False(presentation.IsSdkLoaded);

        presentation.Slides[0].AddTextBox("Pending slide edit");
        OfficeEmbeddedPayloadInfo metadata = Assert.Single(presentation.GetEmbeddedPayloads());
        Assert.Equal(actual.Length, metadata.Length);
        Assert.Null(metadata.Sha256);
        Assert.False(presentation.IsSdkLoaded);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ImportingASlidePreservesOpaquePartBytesAndRelationshipIds(bool strictDestination) {
        const string vendor = "urn:officeimo:fixture:opaque";
        const string nested = "urn:officeimo:fixture:nested";
        const string payload = "/ppt/slides/udata/data.vendor";
        const string child = "/ppt/slides/udata/udata/data2.vendor";
        const string id = "rIdVendorPayload";
        const string childId = "rIdVendorChild";
        const string hyperlink = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "hyperlink";
        const string vendorType = "application/vnd.openxmlformats-officedocument.drawingml.chart+xml";
        byte[] original = System.Text.Encoding.UTF8.GetBytes(
            "<vendor xmlns:r=\"http://purl.oclc.org/ooxml/officeDocument/relationships\" />");
        byte[] originalChild = { 23, 41 };
        using var authored = PowerPointDocument.Create();
        authored.AddSlide().AddTextBox("Source slide");
        using var sourcePackage = OfficeOpcEditablePackage.Open(new MemoryStream(authored.ToBytes(), writable: false));
        sourcePackage.CreateBinaryPart(payload, vendorType, original);
        sourcePackage.CreateBinaryPart(child, vendorType, originalChild);
        sourcePackage.AddRelationship(Slide, vendor, payload, id: id);
        sourcePackage.AddRelationship(payload, nested, child, id: childId);
        sourcePackage.AddRelationship(payload, hyperlink, "udata/data2.vendor#record", id: "rIdVendorHyperlink");
        sourcePackage.AddRelationship(payload, hyperlink, "../slide1.xml#source", id: "rIdSourceSlide");

        const int presentation = OfficeXmlNamespaces.PresentationML;
        OfficeXmlTree sourceSlide = sourcePackage.GetXml(Slide);
        int extensionList = PowerPointDocument.Append(sourceSlide, sourceSlide.Root, presentation, "extLst");
        int extension = PowerPointDocument.Append(sourceSlide, extensionList, presentation, "ext");
        sourceSlide.SetAttribute(extension, OfficeXmlNamespaces.None, "uri", vendor);
        int vendorNode = PowerPointDocument.Append(sourceSlide, extension, sourcePackage.Namespaces.GetId(vendor), "payload");
        sourceSlide.SetAttribute(vendorNode, OfficeXmlNamespaces.Relationships, "id", id);

        using var fixture = new MemoryStream();
        sourcePackage.Save(fixture);
        fixture.Position = 0;
        using var source = PowerPointDocument.Load(fixture);
        using var existing = PowerPointDocument.Create();
        existing.AddSlide().AddTextBox("Existing slide");
        byte[] targetBytes = existing.ToBytes();
        if (strictDestination) targetBytes = PowerPointUnchangedSaveTests.CreateStrictDeck(targetBytes);
        using var target = PowerPointDocument.Load(new MemoryStream(targetBytes, writable: false));
        Assert.Equal("Source slide", Assert.Single(target.ImportSlide(source, 0).TextBoxes).Text);

        using var output = OfficeOpcPackage.Open(new MemoryStream(target.ToBytes(), writable: false));
        Assert.False(source.IsSdkLoaded);
        Assert.False(target.IsSdkLoaded);
        const string importedSlide = "/ppt/slides/slide2.xml";
        OfficeOpcRelationship link = Assert.Single(output.GetRelationships(importedSlide), relationship => relationship.Type == vendor);
        Assert.Equal(id, link.Id);
        Assert.Equal("/ppt/slides/udata/datarIdVendorPayload", link.Target);
        using OfficePooledBytes payloadBytes = output.ReadPart(link.TargetPartName!);
        Assert.Equal(original, payloadBytes.Array.AsSpan(0, payloadBytes.Length).ToArray());
        OfficeOpcRelationship nestedLink = Assert.Single(output.GetRelationships(link.TargetPartName), relationship => relationship.Type == nested);
        Assert.Equal(childId, nestedLink.Id);
        Assert.Equal("/ppt/slides/udata/udata/data2rIdVendorChild", nestedLink.Target);
        using OfficePooledBytes nestedBytes = output.ReadPart(nestedLink.TargetPartName!);
        Assert.Equal(originalChild, nestedBytes.Array.AsSpan(0, nestedBytes.Length).ToArray());
        OfficeOpcRelationship alias = Assert.Single(output.GetRelationships(link.TargetPartName),
            relationship => relationship.Type == hyperlink && relationship.Id == "rIdVendorHyperlink");
        Assert.Equal("udata/data2rIdVendorChild#record", alias.Target);
        Assert.Equal(nestedLink.TargetPartName, alias.TargetPartName);
        OfficeOpcRelationship back = Assert.Single(output.GetRelationships(link.TargetPartName),
            relationship => relationship.Type == hyperlink && relationship.Id == "rIdSourceSlide");
        Assert.Equal("../slide2.xml#source", back.Target);
        Assert.Equal(importedSlide, back.TargetPartName);

        using OfficePooledBytes slide = output.ReadPart(importedSlide);
        OfficeXmlTree actual = OfficeXmlTree.Parse(slide.Array, slide.Length, new OfficeXmlNamespaces.Table());
        int list = actual.FindChild(actual.Root, presentation, "extLst");
        int entry = actual.FindChild(list, presentation, "ext");
        int vendorPayload = actual.FindChild(entry, actual.Namespaces.GetId(vendor), "payload");
        Assert.Equal(id, actual.GetAttribute(vendorPayload, OfficeXmlNamespaces.Relationships, "id"));
    }

    [Fact]
    public void ImportingSharedOpaquePartsCopiesOnePartPerSourceIdentity() {
        const string vendor = "urn:officeimo:fixture:shared";
        const int levels = 8;
        using var authored = PowerPointDocument.Create();
        authored.AddSlide().AddTextBox("Shared parts");
        using var package = OfficeOpcEditablePackage.Open(new MemoryStream(authored.ToBytes(), writable: false));
        for (int level = 0; level < levels; level++) {
            string left = Name(level, 'a');
            string right = Name(level, 'b');
            package.CreateBinaryPart(left, "application/octet-stream", new byte[] { 5, 7 });
            package.CreateBinaryPart(right, "application/octet-stream", new byte[] { 11, 13 });
            if (level == 0) {
                Link(Slide);
            } else {
                Link(Name(level - 1, 'a'));
                Link(Name(level - 1, 'b'));
            }

            void Link(string owner) {
                package.AddRelationship(owner, vendor, left, id: "rIdLeft");
                package.AddRelationship(owner, vendor, right, id: "rIdRight");
            }
        }

        using var fixture = new MemoryStream();
        package.Save(fixture);
        fixture.Position = 0;
        using var source = PowerPointDocument.Load(fixture);
        using var target = PowerPointDocument.Create();
        target.ImportSlide(source, 0);

        using var output = OfficeOpcPackage.Open(new MemoryStream(target.ToBytes(), writable: false));
        string[] first = Targets(Slide);
        Assert.Equal(2, first.Length);
        for (int level = 1; level < levels; level++) {
            string[] next = Targets(first[0]);
            Assert.Equal(2, next.Length);
            Assert.Equal(next, Targets(first[1]));
            first = next;
        }
        Assert.Empty(Targets(first[0]));
        Assert.Empty(Targets(first[1]));
        Assert.False(source.IsSdkLoaded);
        Assert.False(target.IsSdkLoaded);

        string[] Targets(string owner) => output.GetRelationships(owner)
            .Where(relationship => relationship.Type == vendor).Select(relationship => relationship.TargetPartName!).ToArray();

        static string Name(int level, char side) => "/vendor/part" + level.ToString(System.Globalization.CultureInfo.InvariantCulture) + side + ".bin";
    }

    [Fact]
    public void ImportRejectsVendorRelationshipCountsOverTheLimitBeforeEditing() {
        const string vendor = "urn:officeimo:fixture:vendor-budget";
        const string payload = "/vendor/data.bin";
        using var authored = PowerPointDocument.Create();
        authored.AddSlide().AddTextBox("Budget boundary");
        using var package = OfficeOpcEditablePackage.Open(new MemoryStream(authored.ToBytes(), writable: false));
        package.CreateBinaryPart(payload, "application/octet-stream", new byte[] { 3 });
        package.AddRelationship(Slide, vendor, payload);
        int limit = OfficePackageSecurityOptions.SecureDefaults.MaxRelationships;
        for (int index = 0; index <= limit; index++) {
            package.AddRelationship(payload, vendor, "https://example.test/item", external: true);
        }

        using var bytes = new MemoryStream();
        package.Save(bytes);
        bytes.Position = 0;
        using var source = PowerPointDocument.Load(bytes);
        using var target = PowerPointDocument.Create();

        Assert.Throws<InvalidDataException>(() => target.ImportSlide(source, 0));
        Assert.Empty(target.Slides);
        Assert.False(target.IsSdkLoaded);
    }

    [Fact]
    public void OwnedReadsRespectDecodedWorkLimitsAndReturnDetachedStreams() {
        const int payloadLength = 2 * 1024 * 1024;
        byte[] package = CreateFixture(payloadLength, incompressible: true);
        using var source = new CountingInput(package);
        using var presentation = PowerPointDocument.Load(source, new PowerPointLoadOptions { AccessMode = DocumentAccessMode.ReadOnly });
        using var bounded = presentation.InspectEmbeddedPayloads(new OfficeEmbeddedPayloadInspectionOptions {
            MaxPayloadBytes = payloadLength, MaxTotalPayloadBytes = payloadLength, MaxReadBytes = 64
        });
        OfficeEmbeddedPayloadInfo metadata = Assert.Single(bounded.Payloads);
        Assert.False(metadata.HasKnownLength);
        Assert.Equal(0, bounded.ReadBytes);

        source.BytesRead = 0;
        OfficeInspectionResourceLimitException exception = Assert.Throws<OfficeInspectionResourceLimitException>(() => bounded.OpenRead(0));
        Assert.Equal("MaxReadBytes", exception.LimitName);
        Assert.Equal(65, bounded.ReadBytes);
        Assert.InRange(source.BytesRead, 1, 64 * 1024);

        using Stream detached = presentation.OpenEmbeddedPayload(PayloadIdentity, payloadLength);
        Assert.False(presentation.IsSdkLoaded);
        using var session = presentation.InspectEmbeddedPayloads();
        _ = presentation.OpenXmlDocument;
        using Stream rebound = session.OpenRead(0);
        Assert.Equal(payloadLength, rebound.Length);
        presentation.Dispose();

        Assert.Equal(payloadLength, detached.Length);
        Assert.Equal(29, detached.ReadByte());
    }

    [Fact]
    public void InterleavedRelationshipsStillExposeTheOriginalEmbeddedPayload() {
        using var presentation = PowerPointDocument.Load(new MemoryStream(CreateInterleavedFixture(), writable: false));
        OfficeEmbeddedPayloadInfo info = Assert.Single(presentation.GetEmbeddedPayloads());
        Assert.Equal(PayloadIdentity, info.Id);
        Assert.Equal(256, info.Length);
        using OfficeEmbeddedPayloadInspection inspection = presentation.InspectEmbeddedPayloads();
        Assert.Equal(PayloadIdentity, Assert.Single(inspection.Payloads).Id);
        Assert.Equal(0, inspection.ReadBytes);
        using Stream payload = presentation.OpenEmbeddedPayload(PayloadIdentity, 256);
        Assert.Equal(256, payload.Length);
        Assert.Equal(29, payload.ReadByte());
        Assert.False(presentation.IsSdkLoaded);
    }

    [Fact]
    public void EditsAnInterleavedTemplateWithoutOpeningTheSdk() {
        using var presentation = PowerPointDocument.Load(new MemoryStream(CreateInterleavedFixture(template: true), writable: false));
        Assert.Equal(".potx", presentation.SourceFormatDescriptor.Extension);
        Assert.Single(presentation.Slides).AddTextBox("Edited template");
        byte[] saved = presentation.ToBytes();

        Assert.False(presentation.IsSdkLoaded);
        using var output = PresentationDocument.Open(new MemoryStream(saved), false);
        SlidePart slide = Assert.Single(output.PresentationPart!.SlideParts);
        Assert.Contains("Edited template", slide.Slide!.InnerText, StringComparison.Ordinal);
        using Stream payload = Assert.Single(slide.EmbeddedPackageParts).GetStream();
        Assert.Equal(256, payload.Length);
        Assert.Equal(29, payload.ReadByte());
        using var package = OfficeOpcPackage.Open(new MemoryStream(saved, writable: false));
        Assert.False(package.PartExists("/ppt/embeddings/orphan.bin"));
        OfficeOpcRelationship layout = Assert.Single(package.GetRelationships(Slide), link =>
            link.Type == OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "slideLayout");
        Assert.Equal(layout.TargetPartName, layout.Target);
    }

    [Fact]
    public void ClearingSlidesRemovesAssetsOwnedByAnInterleavedRelationshipPart() {
        using var presentation = PowerPointDocument.Load(new MemoryStream(CreateInterleavedFixture(), writable: false));
        Assert.Single(presentation.Slides);

        presentation.ClearSlides();
        byte[] saved = presentation.ToBytes();
        Assert.False(presentation.IsSdkLoaded);

        using var package = OfficeOpcPackage.Open(new MemoryStream(saved, writable: false));
        Assert.False(package.PartExists(Slide));
        Assert.False(package.PartExists(PackagePart));
        Assert.False(package.HasInterleavedParts);
    }


    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ClearingSlidesPreservesPackageMediaAndTemplateRelationships(bool usedByMaster) {
        const string audio = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "audio";
        const string media = "/media/mediadatawav";
        const string master = "/ppt/slideMasters/slideMaster1.xml";
        byte[] payload = { 5, 8, 13, 21 };
        using var source = PowerPointDocument.Create();
        using var input = new MemoryStream(payload, writable: false);
        source.AddSlide().AddAudio(input, "audio/wav", ".wav");
        using var package = OfficeOpcEditablePackage.Open(new MemoryStream(source.ToBytes(), writable: false));
        Assert.True(package.PartExists(media));
        if (usedByMaster) package.AddRelationship(master, audio, media, id: "rIdMasterAudio");
        using var fixture = new MemoryStream();
        package.Save(fixture);
        fixture.Position = 0;

        using var presentation = PowerPointDocument.Load(fixture);
        presentation.ClearSlides();
        byte[] saved = presentation.ToBytes();

        Assert.False(presentation.IsSdkLoaded);
        Assert.Empty(presentation.Slides);
        using var reopened = OfficeOpcPackage.Open(new MemoryStream(saved, writable: false));
        Assert.True(reopened.PartExists(media));
        using Stream content = reopened.OpenPartContentStream(media, default);
        using var copy = new MemoryStream();
        content.CopyTo(copy);
        Assert.Equal(payload, copy.ToArray());
        Assert.Equal(usedByMaster ? media : null, reopened.GetRelatedPartName(master, audio));
    }

    private static byte[] CreateInterleavedFixture(bool template = false) {
        byte[] fixture = CreateFixture(256);
        using var bytes = new MemoryStream();
        bytes.Write(fixture, 0, fixture.Length);
        bytes.Position = 0;
        if (template) {
            using var document = PresentationDocument.Open(bytes, true);
            document.ChangeDocumentType(DocumentFormat.OpenXml.PresentationDocumentType.Template);
        }
        using (var archive = new ZipArchive(bytes, ZipArchiveMode.Update, leaveOpen: true)) {
            string path = OfficeOpcPartNames.GetRelationshipsPartName(Slide).TrimStart('/');
            ZipArchiveEntry original = archive.GetEntry(path)!;
            using var xml = new MemoryStream();
            using (Stream input = original.Open()) input.CopyTo(xml);
            original.Delete();
            byte[] content = xml.ToArray();
            int middle = content.Length / 2;
            using (Stream first = archive.CreateEntry(path + "/[0].piece").Open())
                first.Write(content, 0, middle);
            using (Stream last = archive.CreateEntry(path + "/[1].last.piece").Open())
                last.Write(content, middle, content.Length - middle);
        }

        return bytes.ToArray();
    }
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void MalformedRelationshipsDoNotProducePayloadDescriptors(bool duplicateId) {
        using var storage = OfficeOpcEditablePackage.Open(new MemoryStream(CreateFixture(256), writable: false));
        storage.CreateBinaryPart("/ppt/embeddings/second.bin", "application/octet-stream", new byte[] { 2 });
        if (duplicateId) {
            const int ns = OfficeXmlNamespaces.PackageRelationships;
            OfficeXmlTree relationships = storage.GetRelationships(Slide);
            int relationship = relationships.CreateElement(ns, "Relationship");
            relationships.SetAttribute(relationship, OfficeXmlNamespaces.None, "Id", PayloadId);
            relationships.SetAttribute(relationship, OfficeXmlNamespaces.None, "Type", RelationshipType);
            relationships.SetAttribute(relationship, OfficeXmlNamespaces.None, "Target", "/ppt/embeddings/second.bin");
            relationships.Append(relationships.Root, relationship);
        } else {
            storage.AddRelationship(Slide, OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "slideLayout", "/ppt/embeddings/second.bin");
        }
        using var bytes = new MemoryStream();
        storage.Save(bytes);
        byte[] fixture = bytes.ToArray();
        using var presentation = PowerPointDocument.Load(new MemoryStream(fixture, writable: false));
        Assert.Throws<InvalidDataException>(() => presentation.InspectEmbeddedPayloads().Dispose());
        Assert.False(presentation.IsSdkLoaded);
    }

    [Fact]
    public void PayloadReadsAndHashesStopAtTheDeclaredDecodedLength() {
        byte[] fixture = CreateFixture(256);
        SetDeclaredPayloadSize(fixture, 1);
        using var baseline = PowerPointDocument.Load(new MemoryStream(fixture, writable: false));
        _ = baseline.OpenXmlDocument;
        using var presentation = PowerPointDocument.Load(new MemoryStream(fixture, writable: false));
        OfficeEmbeddedPayloadInfo metadata = Assert.Single(presentation.GetEmbeddedPayloads());
        Assert.Equal(1, metadata.Length);
#if NETFRAMEWORK
        Exception? baselineFailure = Record.Exception(() => baseline.GetEmbeddedPayloads(includeSha256: true));
        Assert.Equal("System.IO.FileFormatException", baselineFailure?.GetType().FullName);
        Assert.Throws<InvalidDataException>(() => presentation.GetEmbeddedPayloads(includeSha256: true));
        Assert.Throws<InvalidDataException>(() => presentation.OpenEmbeddedPayload(PayloadIdentity, 1));
#else
        OfficeEmbeddedPayloadInfo expected = Assert.Single(baseline.GetEmbeddedPayloads(includeSha256: true));
        OfficeEmbeddedPayloadInfo hashed = Assert.Single(presentation.GetEmbeddedPayloads(includeSha256: true));
        using Stream payload = presentation.OpenEmbeddedPayload(PayloadIdentity, 1);
        Assert.Equal(expected.Length, hashed.Length);
        Assert.Equal(expected.Sha256, hashed.Sha256);
        Assert.Equal(1, payload.Length);
        Assert.Equal(29, payload.ReadByte());
#endif
        Assert.False(presentation.IsSdkLoaded);
    }

    private static void SetDeclaredPayloadSize(byte[] fixture, uint size) {
        int end = fixture.Length - 22; // These fixtures have neither a ZIP comment nor a ZIP64 directory.
        Assert.Equal(0x06054b50u, BinaryPrimitives.ReadUInt32LittleEndian(fixture.AsSpan(end)));
        int entry = BinaryPrimitives.ReadInt32LittleEndian(fixture.AsSpan(end + 16));
        while (entry < end) {
            Assert.Equal(0x02014b50u, BinaryPrimitives.ReadUInt32LittleEndian(fixture.AsSpan(entry)));
            int nameLength = BinaryPrimitives.ReadUInt16LittleEndian(fixture.AsSpan(entry + 28));
            int extraLength = BinaryPrimitives.ReadUInt16LittleEndian(fixture.AsSpan(entry + 30));
            int commentLength = BinaryPrimitives.ReadUInt16LittleEndian(fixture.AsSpan(entry + 32));
            if (Encoding.UTF8.GetString(fixture, entry + 46, nameLength) == PackagePart.TrimStart('/')) {
                Assert.Equal(8, BinaryPrimitives.ReadUInt16LittleEndian(fixture.AsSpan(entry + 10)));
                int local = BinaryPrimitives.ReadInt32LittleEndian(fixture.AsSpan(entry + 42));
                BinaryPrimitives.WriteUInt32LittleEndian(fixture.AsSpan(local + 22), size);
                BinaryPrimitives.WriteUInt32LittleEndian(fixture.AsSpan(entry + 24), size);
                return;
            }
            entry += 46 + nameLength + extraLength + commentLength;
        }
        throw new InvalidOperationException("The fixture is missing its payload.");
    }

    private sealed class CountingInput(byte[] data) : MemoryStream(data, writable: false) {
        internal long BytesRead { get; set; }

        public override int Read(byte[] buffer, int offset, int count) {
            int read = base.Read(buffer, offset, count);
            BytesRead += read;
            return read;
        }
    }

    private static byte[] CreateFixture(int length, bool incompressible = false) {
        using var presentation = PowerPointDocument.Create();
        presentation.AddSlide(PowerPointSlideLayoutType.Blank);
        using var package = OfficeOpcEditablePackage.Open(new MemoryStream(presentation.ToBytes(), writable: false));
        byte[] data = new byte[length];
        if (incompressible) new Random(3706).NextBytes(data);
        else for (int index = 0; index < data.Length; index++) data[index] = 29;
        data[0] = 29;
        package.CreateBinaryPart(PackagePart, "application/octet-stream", data);
        package.AddRelationship(Slide, RelationshipType, PackagePart, id: PayloadId);
        package.CreateBinaryPart("/ppt/embeddings/orphan.bin", "application/octet-stream", new byte[] { 1 });
        OfficeXmlTree xml = package.GetXml(Slide);
        int list = xml.CreateElement(OfficeXmlNamespaces.PresentationML, "extLst");
        xml.Append(xml.Root, list);
        int extension = xml.CreateElement(OfficeXmlNamespaces.PresentationML, "ext");
        xml.SetAttribute(extension, OfficeXmlNamespaces.None, "uri", "urn:fixture:unknown");
        xml.Append(list, extension);
        int decoy = xml.CreateElement(OfficeXmlNamespaces.PresentationML, "oleObj");
        xml.SetAttribute(decoy, OfficeXmlNamespaces.Relationships, "id", "rIdOrphan");
        xml.Append(extension, decoy);
        using var output = new MemoryStream();
        package.Save(output);
        return output.ToArray();
    }
}
