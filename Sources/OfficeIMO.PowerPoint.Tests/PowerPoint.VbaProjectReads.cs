using System.IO.Compression;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.PowerPoint;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class PowerPointVbaProjectReadTests {
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ReadsTheOriginalBytesAndMetadataForAnInertVbaProject(bool includeSignature) {
        byte[] project = ReadInertProject();
        byte[] fixture = CreateFixture(project, includeSignature);
        using var package = PowerPointPackageFixture.Open(fixture);
        VbaProjectPart projectPart = package.PresentationPart!.VbaProjectPart!;
        using var hash = System.Security.Cryptography.SHA256.Create();
        string expectedHash = BitConverter.ToString(hash.ComputeHash(project)).Replace("-", "").ToLowerInvariant();
        string[] expectedModules = OfficeVbaProject.Load(project).Modules.Select(module => module.Name)
            .OrderBy(name => name, StringComparer.OrdinalIgnoreCase).ToArray();
        using var presentation = LoadReadOnly(fixture);

        Assert.True(presentation.HasVbaProject);
        OfficeVbaProjectInfo descriptor = Assert.IsType<OfficeVbaProjectInfo>(presentation.InspectVbaProjectMetadata());
        Assert.Equal(projectPart.Uri.OriginalString, descriptor.PartUri);
        Assert.Equal(projectPart.ContentType, descriptor.ContentType);
        Assert.Equal(includeSignature, descriptor.HasSignature);
        Assert.False(descriptor.HasKnownLength);
        Assert.False(descriptor.ModuleInspectionRequested);
        Assert.Empty(descriptor.ModuleNames);
        Assert.Null(descriptor.Sha256);
        Assert.Equal(project, presentation.GetVbaProjectBytes(project.Length));
        Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => presentation.GetVbaProjectBytes(project.Length - 1));
        Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => presentation.InspectVbaProject(maxBytes: project.Length - 1));

        OfficeVbaProjectInfo actual = Assert.IsType<OfficeVbaProjectInfo>(presentation.InspectVbaProject(includeSha256: true));
        Assert.Equal(project.LongLength, actual.Length);
        Assert.Equal(expectedHash, actual.Sha256);
        Assert.Equal(expectedModules, actual.ModuleNames);
        Assert.NotEmpty(actual.ModuleNames);
        Assert.Equal(includeSignature, actual.HasSignature);
        Assert.True(actual.ModuleInspectionRequested);
    }

    [Fact]
    public void SameSubtypeSaveRetainsTheVbaProjectAndSignatureBytes() {
        byte[] project = ReadInertProject();
        byte[] fixture = CreateFixture(project, includeSignature: true);
        using var presentation = PowerPointDocument.Load(new MemoryStream(fixture, writable: false));
        Assert.Single(presentation.Slides).AddTextBox("Saved with VBA");
        byte[] saved = presentation.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Pptm });

        using var reopened = PowerPointDocument.Load(new MemoryStream(saved, writable: false));
        Assert.Equal(".pptm", reopened.SourceFormatDescriptor.Extension);
        Assert.Equal(project, reopened.GetVbaProjectBytes());
        Assert.True(reopened.InspectVbaProjectMetadata()!.HasSignature);
        Assert.Contains(Assert.Single(reopened.Slides).TextBoxes, box => box.Text == "Saved with VBA");
        using var originalPackage = PresentationDocument.Open(new MemoryStream(fixture, writable: false), false);
        using var savedPackage = PresentationDocument.Open(new MemoryStream(saved, writable: false), false);
        OpenXmlPart originalSignature = Assert.Single(originalPackage.PresentationPart!.VbaProjectPart!.Parts).OpenXmlPart;
        OpenXmlPart savedSignature = Assert.Single(savedPackage.PresentationPart!.VbaProjectPart!.Parts).OpenXmlPart;
        using var expected = new MemoryStream();
        using var actual = new MemoryStream();
        using (Stream entry = originalSignature.GetStream()) entry.CopyTo(expected);
        using (Stream entry = savedSignature.GetStream()) entry.CopyTo(actual);
        Assert.Equal(expected.ToArray(), actual.ToArray());
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void OwnedVbaMutationRemovesTheOriginalSignatureAndKeepsTheMacroSubtype(bool remove) {
        const string projectType = "http://schemas.microsoft.com/office/2006/relationships/vbaProject";
        byte[] bytes = ReadInertProject();
        byte[] fixture = CreateFixture(bytes, includeSignature: true);
        using var original = OfficeOpcPackage.Open(new MemoryStream(fixture, writable: false));
        string main = original.GetRelatedPartName(null, OfficeOpcPackage.OfficeDocumentRelationshipType)!;
        OfficeOpcRelationship project = Assert.Single(original.GetRelationships(main), edge => edge.Type == projectType);
        string signature = Assert.Single(original.GetRelationships(project.TargetPartName)).TargetPartName!;

        using var presentation = PowerPointDocument.Load(new MemoryStream(fixture, writable: false));
        if (remove) {
            Assert.True(presentation.RemoveVbaProject());
            Assert.False(presentation.RemoveVbaProject());
            Assert.False(presentation.HasVbaProject);
        } else {
            byte[] callerOwned = (byte[])bytes.Clone();
            presentation.SetVbaProjectBytes(callerOwned);
            callerOwned[callerOwned.Length - 1] ^= 0xFF;
            Assert.Equal(bytes, presentation.GetVbaProjectBytes());
            Assert.False(presentation.InspectVbaProjectMetadata()!.HasSignature);
        }
        byte[] saved = presentation.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Pptm });

        using var actual = OfficeOpcPackage.Open(new MemoryStream(saved, writable: false));
        Assert.False(actual.PartExists(signature));
        Assert.Equal(!remove, actual.PartExists(project.TargetPartName!));
        if (remove) {
            Assert.DoesNotContain(actual.GetRelationships(main), edge => edge.Type == projectType);
        } else {
            OfficeOpcRelationship savedProject = Assert.Single(actual.GetRelationships(main), edge => edge.Type == projectType);
            Assert.Equal(project.Id, savedProject.Id);
            Assert.Equal(project.TargetPartName, savedProject.TargetPartName);
        }
        using var reopened = PowerPointDocument.Load(new MemoryStream(saved, writable: false));
        Assert.Equal(".pptm", reopened.SourceFormatDescriptor.Extension);
        Assert.Equal(!remove, reopened.HasVbaProject);
    }

    [Theory]
    [InlineData(null)]
    [InlineData("application/vnd.ms-office.vbaProject")]
    [InlineData("application/vnd.ms-office.VbaProject")]
    public void AddsAndReaddsAVbaProjectWithTheSdkPartNames(string? orphanContentType) {
        using var original = PowerPointDocument.Create();
        byte[] fixture = original.ToBytes();
        if (orphanContentType != null) {
            using var package = OfficeOpcEditablePackage.Open(new MemoryStream(fixture, writable: false));
            package.CreateBinaryPart("/ppt/old.bin", orphanContentType, new byte[] { 7 });
            using var edited = new MemoryStream();
            package.Save(edited);
            fixture = edited.ToArray();
        }

        using var baselineStream = new MemoryStream();
        baselineStream.Write(fixture, 0, fixture.Length);
        baselineStream.Position = 0;
        using var baseline = PresentationDocument.Open(baselineStream, true);
        PresentationPart baselinePart = baseline.PresentationPart!;
        using var presentation = PowerPointDocument.Load(new MemoryStream(fixture, writable: false));
        byte[] bytes = ReadInertProject();
        Assert.False(presentation.RemoveVbaProject());

        for (int attempt = 0; attempt < 2; attempt++) {
            VbaProjectPart expected = baselinePart.AddNewPart<VbaProjectPart>();
            using var input = new MemoryStream(bytes, writable: false);
            expected.FeedData(input);
            presentation.SetVbaProjectBytes(bytes);

            Assert.Equal(bytes, presentation.GetVbaProjectBytes());
            Assert.Equal(expected.Uri.OriginalString, presentation.InspectVbaProjectMetadata()!.PartUri);
            Assert.True(baselinePart.DeletePart(expected));
            Assert.True(presentation.RemoveVbaProject());
        }
    }

    [Fact]
    public void MacroFreeSaveLeavesOutAProjectOnlyWhenTheLossIsAccepted() {
        using var original = PowerPointDocument.Create();
        using var presentation = PowerPointDocument.Load(new MemoryStream(original.ToBytes(), writable: false));
        byte[] bytes = ReadInertProject();
        presentation.SetVbaProjectBytes(bytes);

        using var refused = new MemoryStream();
        OfficeConversionReport report = Assert.Throws<OfficeConversionException>(() => presentation.Save(refused)).Report;
        Assert.True(report.HasLoss);
        Assert.Equal(0, refused.Length);
        byte[] saved = presentation.ToBytes(new PowerPointSaveOptions { LossPolicy = OfficeLossPolicy.Report });

        using var reopened = PowerPointDocument.Load(new MemoryStream(saved, writable: false));
        Assert.Equal(".pptx", reopened.SourceFormatDescriptor.Extension);
        Assert.False(reopened.HasVbaProject);
        Assert.Equal(bytes, presentation.GetVbaProjectBytes());
    }

    [Theory]
    [InlineData(".potm", true)]
    [InlineData(".pptx", false)]
    public void ConvertingSubtypePreservesVbaOnlyInTheMacroEnabledOutput(string extension, bool preservesVba) {
        byte[] bytes = ReadInertProject();
        byte[] fixture = CreateFixture(bytes, includeSignature: true);
        using var presentation = PowerPointDocument.Load(new MemoryStream(fixture, writable: false));
        string path = Path.Combine(Path.GetTempPath(), "OfficeIMO-SubtypeVba-" + Guid.NewGuid().ToString("N") + extension);
        try {
            OfficeConversionReport report = presentation.SaveCopy(path, new PowerPointSaveOptions { LossPolicy = OfficeLossPolicy.Report });
            using var saved = PowerPointDocument.Load(path);

            Assert.Equal(!preservesVba, report.HasLoss);
            Assert.Equal(extension, saved.SourceFormatDescriptor.Extension);
            Assert.Equal(preservesVba, saved.HasVbaProject);
            if (preservesVba) {
                Assert.Equal(bytes, saved.GetVbaProjectBytes());
                Assert.True(saved.InspectVbaProjectMetadata()!.HasSignature);
            }
            Assert.Equal(".pptm", presentation.SourceFormatDescriptor.Extension);
            Assert.Equal(bytes, presentation.GetVbaProjectBytes());
            Assert.True(presentation.InspectVbaProjectMetadata()!.HasSignature);
        } finally {
            if (File.Exists(path)) File.Delete(path);
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void VbaMutationDistinguishesEscapedCacheAndLivePartNames(bool remove) {
        const string projectType = "http://schemas.microsoft.com/office/2006/relationships/vbaProject";
        const string cache = "/ppt/cache%2520copy.bin";
        const string kept = "/ppt/cache%20copy.bin";
        byte[] bytes = ReadInertProject();
        byte[] fixture = CreateFixture(bytes, includeSignature: false);
        using var package = OfficeOpcEditablePackage.Open(new MemoryStream(fixture, writable: false));
        using var packageInfo = OfficeOpcPackage.Open(new MemoryStream(fixture, writable: false));
        string main = packageInfo.GetRelatedPartName(null, OfficeOpcPackage.OfficeDocumentRelationshipType)!;
        string project = packageInfo.GetRelatedPartName(main, projectType)!;
        string slide = packageInfo.GetRelatedPartName(main, OfficeOpcPackage.SlideRelationshipType)!;
        package.CreateBinaryPart(cache, "application/octet-stream", new byte[] { 1 });
        package.CreateBinaryPart(kept, "application/octet-stream", new byte[] { 2 });
        package.AddRelationship(project, "urn:officeimo:vba-cache", cache);
        package.AddRelationship(slide, OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "package", kept);
        using var modified = new MemoryStream();
        package.Save(modified);
        modified.Position = 0;

        using var presentation = PowerPointDocument.Load(modified);
        if (remove) Assert.True(presentation.RemoveVbaProject());
        else presentation.SetVbaProjectBytes(bytes);
        byte[] saved = presentation.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Pptm });

        using var actual = OfficeOpcPackage.Open(new MemoryStream(saved, writable: false));
        Assert.False(actual.PartExists(cache));
        Assert.True(actual.PartExists(kept));
        Assert.Contains(actual.GetRelationships(slide), relationship => relationship.TargetPartName == kept);
    }

    [Fact]
    public void VbaAddDeclaresTheContentTypeOfANewRelationshipPart() {
        const string main = "/ppt/presentation.xml";
        byte[] project = ReadInertProject();
        using var package = OfficeOpcEditablePackage.Create();
        OfficeXmlTree root = package.CreateXmlPart(main, "application/vnd.ms-powerpoint.presentation.macroEnabled.main+xml",
            OfficeXmlNamespaces.PresentationML, "presentation");
        root.DeclareNamespace(root.Root, "p", "http://schemas.openxmlformats.org/presentationml/2006/main");
        package.AddRelationship(null, OfficeOpcPackage.OfficeDocumentRelationshipType, main);
        package.SetOverride("/_rels/.rels", OfficeOpcEditablePackage.RelationshipContentType);
        OfficeXmlTree types = package.ContentTypes;
        int defaultRelationships = types.FindChild(types.Root, OfficeXmlNamespaces.ContentTypes, "Default");
        Assert.Equal("rels", types.GetAttribute(defaultRelationships, OfficeXmlNamespaces.None, "Extension"));
        types.SetAttribute(defaultRelationships, OfficeXmlNamespaces.None, "ContentType", "application/xml");
        using var fixture = new MemoryStream();
        package.Save(fixture);
        fixture.Position = 0;

        using var presentation = PowerPointDocument.Load(fixture);
        presentation.SetVbaProjectBytes(project);
        byte[] saved = presentation.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Pptm });

        using var sdk = PresentationDocument.Open(new MemoryStream(saved, writable: false), false);
        Assert.NotNull(sdk.PresentationPart!.VbaProjectPart);
    }

    [Fact]
    public void MacroFreePresentationsReportNoProjectWithoutOpeningTheSdk() {
        using var presentation = PowerPointDocument.Create();
        presentation.AddSlide();

        Assert.False(presentation.HasVbaProject);
        Assert.Null(presentation.GetVbaProjectBytes());
        Assert.Null(presentation.InspectVbaProjectMetadata());
        Assert.Null(presentation.InspectVbaProject());
    }

    [Theory]
    [InlineData("project")]
    [InlineData("signature")]
    [InlineData("slide")]
    public void MalformedRelationshipsRejectVbaInventory(string damagedOwner) {
        const string projectType = "http://schemas.microsoft.com/office/2006/relationships/vbaProject";
        byte[] fixture = CreateFixture(ReadInertProject(), includeSignature: true, includeSlide: damagedOwner != "project");
        using var original = OfficeOpcPackage.Open(new MemoryStream(fixture, writable: false));
        string main = original.GetRelatedPartName(null, OfficeOpcPackage.OfficeDocumentRelationshipType)!;
        string project = original.GetRelatedPartName(main, projectType)!;
        using var package = OfficeOpcEditablePackage.Open(new MemoryStream(fixture, writable: false));
        const int ns = OfficeXmlNamespaces.PackageRelationships;
        switch (damagedOwner) {
            case "project":
                OfficeXmlTree mainRelationships = package.GetRelationships(main);
                string projectId = original.GetRelationships(main).Single(relationship => relationship.Type == projectType).Id;
                for (int node = mainRelationships.FindChild(mainRelationships.Root, ns, "Relationship");
                     node != OfficeXmlTree.NoNode;
                     node = mainRelationships.FindNextSibling(node, ns, "Relationship")) {
                    if (mainRelationships.GetAttribute(node, OfficeXmlNamespaces.None, "Id") == projectId) {
                        mainRelationships.RemoveAttribute(node, OfficeXmlNamespaces.None, "Id");
                        break;
                    }
                }
                break;
            case "signature":
                OfficeXmlTree signatures = package.GetRelationships(project);
                int existing = signatures.FindChild(signatures.Root, ns, "Relationship");
                int duplicate = signatures.CloneElement(existing);
                signatures.Append(signatures.Root, duplicate);
                break;
            default:
                string slide = original.GetRelatedPartName(main, OfficeOpcPackage.SlideRelationshipType)!;
                package.AddRelationship(slide, "urn:officeimo:missing-child", "/ppt/missing-child.xml");
                break;
        }
        using var output = new MemoryStream();
        package.Save(output);
        fixture = output.ToArray();
        using var presentation = LoadReadOnly(fixture);
        Assert.Throws<InvalidDataException>(() => presentation.InspectVbaProjectMetadata());
    }

    [Fact]
    public void VbaInventorySupportsConfiguredPartLimitsWithoutOpeningTheSdk() {
        byte[] fixture = CreateFixture(ReadInertProject(), includeSignature: false);
        using var presentation = PowerPointDocument.Load(new MemoryStream(fixture, writable: false),
            new PowerPointLoadOptions {
                AccessMode = OfficeDocumentAccessMode.ReadOnly,
                PackageOptions = new OfficeOpenXmlPackageOptions { MaxCharactersInPart = 1_000_000 }
            });

        Assert.NotNull(presentation.InspectVbaProjectMetadata());
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void EditsVbaSourceWithTheExistingSignatureAndRecoveryPolicy(bool hasCache) {
        const string cachePart = "/ppt/vba/cache.bin";
        const string olePart = "/ppt/embeddings/object1.bin";
        const string cacheRelationship = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "package";
        const string projectRelationship = "http://schemas.microsoft.com/office/2006/relationships/vbaProject";
        OfficeVbaProject project = OfficeVbaProject.Create("SourceFixture");
        project.AddModule("Helpers", "' original source");
        byte[] original = project.Write().ToBytes();
        byte[] fixture = CreateFixture(original, includeSignature: true);
        if (hasCache) {
            using var reader = OfficeOpcPackage.Open(new MemoryStream(fixture, writable: false));
            string main = reader.GetRelatedPartName(null, OfficeOpcPackage.OfficeDocumentRelationshipType)!;
            string carrier = reader.GetRelatedPartName(main, projectRelationship)!;
            string slide = reader.GetRelatedPartName(main, OfficeOpcPackage.SlideRelationshipType)!;
            using var editable = OfficeOpcEditablePackage.Open(new MemoryStream(fixture, writable: false));
            editable.CreateBinaryPart(cachePart, "application/octet-stream", new byte[] { 5, 9 });
            editable.AddRelationship(carrier, cacheRelationship, cachePart, id: "sourceCache");
            editable.CreateBinaryPart(olePart, "application/vnd.openxmlformats-officedocument.oleObject", new byte[] { 7 });
            editable.AddRelationship(slide, OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "oleObject", olePart, id: "opaqueObject");
            using var modified = new MemoryStream();
            editable.Save(modified);
            fixture = modified.ToArray();
        }

        using var presentation = PowerPointDocument.Load(new MemoryStream(fixture, writable: false));
        Assert.Throws<OfficeIMO.OfficeLimitExceededException>(() => presentation.GetVbaProject(new OfficeVbaReadOptions { MaxProjectBytes = 1 }));
        OfficeVbaProject source = presentation.GetVbaProject()!;
        Assert.Contains("original source", Assert.Single(source.Modules).Source);
        presentation.VbaProject(source, new OfficeVbaEditOptions { MaxRecoveryBytes = 1 });
        Assert.True(presentation.InspectVbaProjectMetadata()!.HasSignature);

        source.SetModuleSource("Helpers", "' revised source");
        Assert.Throws<InvalidOperationException>(() => presentation.VbaProject(source));
        Assert.Throws<InvalidDataException>(() => presentation.VbaProject(source,
            new OfficeVbaEditOptions { RemoveSignatures = true, MaxRecoveryBytes = 1 }));
        Assert.True(presentation.InspectVbaProjectMetadata()!.HasSignature);
        Assert.Equal(original, presentation.GetVbaProjectBytes());

        var options = new OfficeVbaEditOptions { RemoveSignatures = true };
        byte[] expected = source.Write(options).ToBytes();
        presentation.VbaProject(source, options);
        Assert.Equal(expected, presentation.GetVbaProjectBytes());
        byte[] saved = presentation.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Pptm });

        using var reopened = PowerPointDocument.Load(new MemoryStream(saved, writable: false));
        Assert.False(reopened.InspectVbaProjectMetadata()!.HasSignature);
        Assert.Contains("revised source", Assert.Single(reopened.GetVbaProject()!.Modules).Source);
        using var package = OfficeOpcPackage.Open(new MemoryStream(saved, writable: false));
        Assert.Equal(hasCache, package.PartExists(cachePart));
        Assert.Equal(hasCache, package.PartExists(olePart));
        if (hasCache) {
            using var storedCache = package.ReadPart(cachePart);
            Assert.Equal(new byte[] { 5, 9 }, storedCache.Array.Take(storedCache.Length));
        }
    }

    [Fact]
    public void AddsADetachedSourceProjectToAnOwnedPresentation() {
        using var presentation = PowerPointDocument.Create();
        Assert.Null(presentation.GetVbaProject());
        OfficeVbaProject project = OfficeVbaProject.Create();
        project.AddModule("Helpers", "' source only");

        presentation.VbaProject(project);
        byte[] saved = presentation.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Pptm });

        using var reopened = PowerPointDocument.Load(new MemoryStream(saved, writable: false));
        Assert.Contains("source only", Assert.Single(reopened.GetVbaProject()!.Modules).Source);
    }

    [Theory]
    [InlineData("fixed part type")]
    [InlineData("relationship part type")]
    [InlineData("relationship markup")]
    [InlineData("duplicate relationship part type")]
    public void DetachedVbaSourceOperationsRejectMalformedPackageRelationships(string defect) {
        OfficeVbaProject source = OfficeVbaProject.Create();
        source.AddModule("Helpers", "' original source");
        byte[] original = source.Write().ToBytes();
        byte[] seed = CreateFixture(original, includeSignature: false);
        using var info = OfficeOpcPackage.Open(new MemoryStream(seed, writable: false));
        string main = info.GetRelatedPartName(null, OfficeOpcPackage.OfficeDocumentRelationshipType)!;
        string view = info.GetRelatedPartName(main, OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "viewProps")!;
        using var edit = OfficeOpcEditablePackage.Open(new MemoryStream(seed, writable: false));
        if (defect == "relationship markup") {
            OfficeXmlTree relationships = edit.GetRelationships(main);
            relationships.Append(relationships.Root, relationships.CreateElement(OfficeXmlNamespaces.PackageRelationships, "Unexpected"));
        } else if (defect == "duplicate relationship part type") {
            string relationships = OfficeOpcPartNames.GetRelationshipsPartName(main);
            edit.SetOverride(relationships, "application/xml");
            OfficeXmlTree types = edit.ContentTypes;
            int duplicate = types.CreateElement(OfficeXmlNamespaces.ContentTypes, "Override");
            types.SetAttribute(duplicate, OfficeXmlNamespaces.None, "PartName", relationships);
            types.SetAttribute(duplicate, OfficeXmlNamespaces.None, "ContentType", OfficeOpcEditablePackage.RelationshipContentType);
            types.Append(types.Root, duplicate);
        } else {
            edit.SetOverride(defect == "relationship part type" ? OfficeOpcPartNames.GetRelationshipsPartName(main) : view, "application/xml");
        }
        using var output = new MemoryStream();
        edit.Save(output);
        byte[] fixture = output.ToArray();

        using var reader = PowerPointDocument.Load(new MemoryStream(fixture, writable: false));
        Assert.Throws<InvalidDataException>(() => reader.GetVbaProject());

        using var writer = PowerPointDocument.Load(new MemoryStream(fixture, writable: false));
        source.SetModuleSource("Helpers", "' changed source");
        Assert.Throws<InvalidDataException>(() => writer.VbaProject(source));
        Assert.Equal(original, writer.GetVbaProjectBytes());
    }

    [Fact]
    public void ReattachingADetachedVbaSourceProjectKeepsThePartSequence() {
        OfficeVbaProject project = OfficeVbaProject.Create();
        project.AddModule("Helpers", "' source only");
        using var presentation = PowerPointDocument.Create();
        presentation.VbaProject(project);
        Assert.Equal("/ppt/vbaProject.bin", presentation.InspectVbaProjectMetadata()!.PartUri);
        Assert.True(presentation.RemoveVbaProject());

        presentation.VbaProject(project);
        Assert.Equal("/ppt/vbaProject2.bin", presentation.InspectVbaProjectMetadata()!.PartUri);
    }

    private static PowerPointDocument LoadReadOnly(byte[] fixture) =>
        PowerPointDocument.Load(new MemoryStream(fixture, writable: false),
            new PowerPointLoadOptions { AccessMode = OfficeDocumentAccessMode.ReadOnly });

    private static byte[] ReadInertProject() {
        string source = Path.Combine(AppContext.BaseDirectory, "Documents", "ExcelPreservationCorpus", "inert-macro-control.xlsm");
        using var archive = new ZipArchive(File.OpenRead(source), ZipArchiveMode.Read);
        using Stream entry = archive.GetEntry("xl/vbaProject.bin")!.Open();
        using var bytes = new MemoryStream();
        entry.CopyTo(bytes);
        return bytes.ToArray();
    }

    private static byte[] CreateFixture(byte[] project, bool includeSignature, bool includeSlide = true) {
        using var presentation = PowerPointDocument.Create();
        if (includeSlide) presentation.AddSlide(PowerPointSlideLayoutType.Blank).AddTextBox("Inert VBA fixture");
        byte[] data = presentation.ToBytes();
        using var stream = new MemoryStream();
        stream.Write(data, 0, data.Length);
        stream.Position = 0;
        using (var document = PresentationDocument.Open(stream, true)) {
            document.ChangeDocumentType(PresentationDocumentType.MacroEnabledPresentation);
            VbaProjectPart part = document.PresentationPart!.AddNewPart<VbaProjectPart>();
            using var source = new MemoryStream(project, writable: false);
            part.FeedData(source);
            if (includeSignature) {
                var signature = part.AddExtendedPart("http://schemas.microsoft.com/office/2006/relationships/vbaProjectSignature",
                    "application/vnd.ms-office.vbaProjectSignature", ".bin");
                using var payload = new MemoryStream(new byte[] { 7 }, writable: false);
                signature.FeedData(payload);
            }
        }
        return stream.ToArray();
    }
}
