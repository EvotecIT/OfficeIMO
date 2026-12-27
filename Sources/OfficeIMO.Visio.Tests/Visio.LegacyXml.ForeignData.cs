using System.IO.Compression;
using System.Text;
using System.Xml.Linq;
using OfficeIMO.Visio;
using Xunit;

namespace OfficeIMO.Tests;

public class VisioLegacyForeignDataTests {
    private static readonly XNamespace Ns = "http://schemas.microsoft.com/visio/2003/core";
    private static readonly byte[] Pixel = Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=");

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void PreservesForeignBytesThroughXmlPackageAndTypedEdits(bool stencil) {
        var family = stencil ? VisioPackageType.Stencil : VisioPackageType.Drawing;
        using var input = Fixture(stencil, false);
        var imported = VisioLegacyRoutes.LoadXml(input, family);
        Assert.DoesNotContain(imported.Report.Diagnostics, d => d.Code == "VDX_FOREIGN_DATA");
        if (stencil) imported.Value.Masters.Single().Shape.Text = "Edited master";
        else imported.Value.Pages[0].Shapes[0].Text = "Edited diagram";
        byte[] package = imported.Value.ToBytes();
        using (var archive = new ZipArchive(new MemoryStream(package))) {
            var binary = Assert.Single(archive.Entries, entry => entry.FullName.StartsWith("visio/media/foreign", StringComparison.Ordinal));
            using var bytes = new MemoryStream(); using (var stream = binary.Open()) stream.CopyTo(bytes);
            Assert.Equal(Pixel, bytes.ToArray());
        }
        var reopened = VisioDocument.Load(new MemoryStream(package));
        var legacy = reopened.ToVdx();
        Assert.DoesNotContain(legacy.Report.Diagnostics, d => d.Code == "VDX_PACKAGE_PART" && d.Location!.Contains("media"));
        var xml = XDocument.Load(new MemoryStream(legacy.Value));
        var foreign = Assert.Single(xml.Descendants(Ns + "ForeignData"));
        Assert.Equal("Foreign", (string?)foreign.Parent!.Attribute("Type"));
        Assert.Equal("PNG", (string?)foreign.Attribute("CompressionType"));
        Assert.Equal(Pixel, Convert.FromBase64String(foreign.Value));
        Assert.Contains(stencil ? "Edited master" : "Edited diagram", xml.ToString());
        Assert.Equal(Pixel, Convert.FromBase64String(XDocument.Load(new MemoryStream(VisioLegacyRoutes.LoadXml(new MemoryStream(legacy.Value), family).Value.ToVdx().Value)).Descendants(Ns + "ForeignData").Single().Value));
    }

    [Theory]
    [InlineData("package", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", ".xlsx")]
    [InlineData("oleObject", "application/msword", ".doc")]
    public void EmbeddedOfficeDocumentAndItsPreviewSurviveAnEdit(string kind, string documentType, string extension) {
        const string relationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";
        string packageRelationship = relationships + kind;
        using var fixture = Fixture(false, false);
        byte[] source = VisioLegacyRoutes.LoadXml(fixture, VisioPackageType.Drawing).Value.ToBytes();
        string imagePart;
        using (var archive = new ZipArchive(new MemoryStream(source)))
            imagePart = Assert.Single(archive.Entries, entry => entry.FullName.StartsWith("visio/media/foreign", StringComparison.Ordinal)).FullName;
        string embedded = "visio/embeddings/Microsoft_Document1" + extension;
        byte[] workbook = { 0x50, 0x4B, 5, 6, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0 };
        using var edited = new MemoryStream();
        edited.Write(source, 0, source.Length);
        using (var archive = new ZipArchive(edited, ZipArchiveMode.Update, leaveOpen: true)) {
            // Visio links the picture of an embedded object from the part of the object.
            using (var writer = new StreamWriter(archive.CreateEntry("visio/embeddings/_rels/Microsoft_Document1" + extension + ".rels").Open()))
                writer.Write("<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"" + relationships + "image\" Target=\"/" + imagePart + "\"/></Relationships>");
            using (Stream part = archive.CreateEntry(embedded).Open()) part.Write(workbook, 0, workbook.Length);
            PackageEntries.RewriteXml(archive, "[Content_Types].xml", root => {
                XElement entry = root.Elements().Single(element => (string?)element.Attribute("PartName") == "/" + imagePart);
                entry.AddAfterSelf(new XElement(entry.Name, new XAttribute("PartName", "/" + embedded), new XAttribute("ContentType", documentType)));
            });
            PackageEntries.RewriteXml(archive, "visio/pages/page1.xml", root =>
                root.Descendants().Single(element => element.Name.LocalName == "ForeignData").SetAttributeValue("ForeignType", "Object"));
            PackageEntries.RewriteXml(archive, "visio/pages/_rels/page1.xml.rels", root => {
                XElement relationship = root.Elements().Single(element => ((string?)element.Attribute("Type"))!.EndsWith("/image", StringComparison.Ordinal));
                relationship.SetAttributeValue("Type", packageRelationship);
                relationship.SetAttributeValue("Target", "/" + embedded);
            });
        }

        var document = VisioDocument.Load(new MemoryStream(edited.ToArray()));
        document.Pages[0].Shapes[0].Text = "Edited";
        // The page shows the picture stored with the object.
        Assert.DoesNotContain(document.Pages[0].ToImage(new VisioImageExportOptions { Format = OfficeImageExportFormat.Svg }).Diagnostics,
            diagnostic => diagnostic.Code == OfficeImageExportDiagnosticCodes.SourceImageDecodeFallback);

        using var saved = new ZipArchive(new MemoryStream(document.ToBytes()));
        ZipArchiveEntry kept = Assert.Single(saved.Entries, entry => entry.FullName.StartsWith("visio/embeddings/foreign", StringComparison.Ordinal));
        Assert.EndsWith(extension, kept.FullName);
        using var bytes = new MemoryStream(); using (var stream = kept.Open()) stream.CopyTo(bytes);
        Assert.Equal(workbook, bytes.ToArray());
        Assert.Contains(PackageEntries.ReadXml(saved, "visio/pages/_rels/page1.xml.rels").Root!.Elements(), element =>
            (string?)element.Attribute("Type") == packageRelationship && ((string?)element.Attribute("Target"))!.EndsWith(kept.Name, StringComparison.Ordinal));
        Assert.Contains(PackageEntries.ReadXml(saved, "[Content_Types].xml").Root!.Elements(), element => (string?)element.Attribute("ContentType") == documentType);
        XElement preview = Assert.Single(PackageEntries.ReadXml(saved, "visio/embeddings/_rels/" + kept.Name + ".rels").Root!.Elements());
        Assert.Equal(relationships + "image", (string?)preview.Attribute("Type"));
        ZipArchiveEntry picture = Assert.Single(saved.Entries, entry => entry.FullName.StartsWith("visio/media/foreign", StringComparison.Ordinal));
        Assert.EndsWith(picture.Name, (string?)preview.Attribute("Target"));
        using var pixels = new MemoryStream(); using (var stream = picture.Open()) stream.CopyTo(pixels);
        Assert.Equal(Pixel, pixels.ToArray());
        Assert.Equal(kind == "package", document.ToVdx().Report.Diagnostics.Any(diagnostic => diagnostic.Code == "VDX_FOREIGN_PACKAGE"));
    }

    [Theory]
    [InlineData(VisioPackageType.Stencil, false)]
    [InlineData(VisioPackageType.Template, true)]
    public void ImageBearingMasterEditsKeepUntouchedFormulasAndRemoveDeletedResources(VisioPackageType family, bool embedded) {
        using var fixture = Fixture(true, embedded);
        var input = XDocument.Load(fixture);
        XElement sourceShape = input.Descendants(Ns + "Master").Single().Element(Ns + "Shapes")!.Element(Ns + "Shape")!;
        sourceShape.Element(Ns + "XForm")!.Element(Ns + "Height")!.SetAttributeValue("F", "GUARD(3)");
        XElement child = sourceShape.Element(Ns + "Shapes")!.Element(Ns + "Shape")!;
        child.Element(Ns + "XForm")!.Element(Ns + "Width")!.SetAttributeValue("F", "GUARD(2)");
        child.Add(new XElement(Ns + "Connection", new XAttribute("IX", "7"),
            new XElement(Ns + "X", new XAttribute("F", "Width*0.5"), "1"),
            new XElement(Ns + "Y", "0.5")));
        using var stream = new MemoryStream(Encoding.UTF8.GetBytes(input.ToString()));
        var document = VisioLegacyRoutes.LoadXml(stream, family).Value;
        var root = document.Masters.Single().Shape;
        root.Text = "Edited image master";
        root.Width = OfficeLength.Inches(4);
        foreach (var candidate in new[] { document, VisioDocument.Load(new MemoryStream(document.ToBytes())) }) {
            var xml = XDocument.Load(new MemoryStream(candidate.ToVdx().Value));
            XElement savedRoot = xml.Descendants(Ns + "Master").Single().Element(Ns + "Shapes")!.Element(Ns + "Shape")!;
            Assert.Equal("4", savedRoot.Element(Ns + "XForm")!.Element(Ns + "Width")!.Value);
            Assert.Equal("GUARD(3)", (string?)savedRoot.Element(Ns + "XForm")!.Element(Ns + "Height")!.Attribute("F"));
            XElement savedChild = savedRoot.Element(Ns + "Shapes")!.Element(Ns + "Shape")!;
            Assert.Equal("GUARD(2)", (string?)savedChild.Element(Ns + "XForm")!.Element(Ns + "Width")!.Attribute("F"));
            Assert.Equal("Width*0.5", (string?)savedChild.Element(Ns + "Connection")!.Element(Ns + "X")!.Attribute("F"));
            Assert.Equal("Edited image master", savedRoot.Element(Ns + "Text")!.Value);
            Assert.Equal(Pixel, Convert.FromBase64String(savedChild.Element(Ns + "ForeignData")!.Value));
        }
        // Membership edits use the same native merge, and orphaned bytes must not reappear.
        root.ChildList.Clear();
        using var package = new ZipArchive(new MemoryStream(document.ToBytes()));
        Assert.DoesNotContain(package.Entries, entry => entry.FullName.StartsWith("visio/media/foreign") || entry.FullName.StartsWith("visio/embeddings/foreign"));
        Assert.Empty(XDocument.Load(new MemoryStream(document.ToVdx().Value)).Descendants(Ns + "ForeignData"));
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(false, true)]
    [InlineData(true, true)]
    public void ChangedMasterExtentsRetainTheModeledLocalPinWhenNativeCellsAreAbsent(bool explicitPin, bool foreignContent) {
        using var fixture = Fixture(true, false);
        var input = XDocument.Load(fixture);
        if (!foreignContent) input.Descendants(Ns + "ForeignData").Single().Parent!.Remove();
        var transform = input.Descendants(Ns + "Master").Single().Element(Ns + "Shapes")!.Element(Ns + "Shape")!.Element(Ns + "XForm")!;
        if (explicitPin) transform.Add(new XElement(Ns + "LocPinX", "0"), new XElement(Ns + "LocPinY", "0"));
        using var stream = new MemoryStream(Encoding.UTF8.GetBytes(input.ToString()));
        var document = VisioLegacyRoutes.LoadXml(stream, VisioPackageType.Stencil).Value;
        var shape = document.Masters.Single().Shape;
        double localX = shape.LocPinX.ToInches(), localY = shape.LocPinY.ToInches();
        shape.Width = OfficeLength.Inches(4); shape.Height = OfficeLength.Inches(5);
        var reopened = VisioDocument.Load(new MemoryStream(document.ToBytes())).Masters.Single().Shape;
        Assert.Equal(localX, reopened.LocPinX.ToInches());
        Assert.Equal(localY, reopened.LocPinY.ToInches());
    }

    [Fact]
    public void AppliesEmbeddedPayloadPolicyBeforeLoadingForeignObjects() {
        using var input = Fixture(false, true);
        Assert.ThrowsAny<Exception>(() => VisioLegacyRoutes.LoadXml(input, options: VisioLoadOptions.UntrustedDefaults));
        input.Position = 0;
        var imported = VisioLegacyRoutes.LoadXml(input);
        using var disguisedInput = Fixture(false, false);
        var disguised = XDocument.Load(disguisedInput);
        disguised.Descendants(Ns + "ForeignData").Single().Value = Convert.ToBase64String(Encoding.ASCII.GetBytes("opaque object bytes"));
        using var disguisedStream = new MemoryStream(Encoding.UTF8.GetBytes(disguised.ToString()));
        Assert.ThrowsAny<Exception>(() => VisioLegacyRoutes.LoadXml(disguisedStream, options: VisioLoadOptions.UntrustedDefaults));
        Assert.Equal(Pixel, Convert.FromBase64String(XDocument.Load(new MemoryStream(imported.Value.ToVdx().Value)).Descendants(Ns + "ForeignData").Single().Value));
    }

    [Fact]
    public void RejectsExcessForeignResourcesBeforeCreatingAnUnboundedPackage() {
        using var input = Fixture(false, false);
        XDocument xml = XDocument.Load(input);
        XElement shape = xml.Descendants(Ns + "ForeignData").Single().Parent!;
        XElement shapes = shape.Parent!;
        for (int index = 0; index < 1024; index++) {
            var copy = new XElement(shape); copy.SetAttributeValue("ID", (index + 3).ToString()); shapes.Add(copy);
        }
        using var excessive = new MemoryStream(Encoding.UTF8.GetBytes(xml.ToString(SaveOptions.DisableFormatting)));
        Assert.Throws<OfficeInvalidFileException>(() => VisioLegacyRoutes.LoadXml(excessive));
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(false, true)]
    [InlineData(true, true)]
    public void ForeignBytesFollowMovedShapesAndAreRemovedWithTheirLastReference(bool crossDocument, bool occupied) {
        using var sourceXml = Fixture(false, false);
        XDocument xml = XDocument.Load(sourceXml);
        XElement secondPage = new XElement(xml.Descendants(Ns + "Page").Single());
        secondPage.SetAttributeValue("ID", "1"); secondPage.SetAttributeValue("NameU", "Destination");
        foreach (XElement shape in secondPage.Descendants(Ns + "Shape")) shape.SetAttributeValue("ID", (int)shape.Attribute("ID")! + 10);
        byte[] otherBytes = Encoding.UTF8.GetBytes("another embedded object");
        secondPage.Descendants(Ns + "ForeignData").Single().Value = Convert.ToBase64String(otherBytes);
        if (!occupied) secondPage.Element(Ns + "Shapes")!.RemoveNodes();
        xml.Root!.Element(Ns + "Pages")!.Add(secondPage);
        using var input = new MemoryStream(Encoding.UTF8.GetBytes(xml.ToString()));
        var source = VisioLegacyRoutes.LoadXml(input).Value;
        foreach (VisioPage page in source.Pages) page.AutoResizeDrawing = false; // Auto-size is a separate unsupported legacy setting.
        var destination = crossDocument ? VisioDocument.Load(new MemoryStream(source.ToBytes())) : source;
        var moved = source.Pages[0].Shapes[0];
        source.Pages[0].ShapeList.Remove(moved); destination.Pages[1].ShapeList.Add(moved);
        if (crossDocument) destination.Pages[0].ShapeList.Clear();
        XDocument saved = XDocument.Load(new MemoryStream(destination.ToVdx().Value));
        var payloads = saved.Descendants(Ns + "Page").Last().Descendants(Ns + "ForeignData").Select(foreign => Convert.FromBase64String(foreign.Value)).ToList();
        Assert.Contains(payloads, bytes => bytes.SequenceEqual(Pixel));
        Assert.Equal(occupied ? 2 : 1, payloads.Count);
        if (occupied) Assert.Contains(payloads, bytes => bytes.SequenceEqual(otherBytes));
        // Moving a child out of the group exercises the same payload ownership contract.
        var child = moved.Children[0]; moved.ChildList.Remove(child); destination.Pages[1].ShapeList.Add(child);
        destination.Pages[1].ShapeList.Remove(moved);
        Assert.Contains(XDocument.Load(new MemoryStream(destination.ToVdx().Value)).Descendants(Ns + "ForeignData"), foreign => Convert.FromBase64String(foreign.Value).SequenceEqual(Pixel));
        destination.Pages[1].ShapeList.Clear();
        using var deletedPackage = new ZipArchive(new MemoryStream(destination.ToBytes()));
        Assert.DoesNotContain(deletedPackage.Entries, entry => entry.FullName.StartsWith("visio/media/foreign") || entry.FullName.StartsWith("visio/embeddings/foreign"));
        var deletionResult = destination.ToVdx();
        Assert.False(deletionResult.Report.Diagnostics.Any(diagnostic => diagnostic.LossKind == OfficeConversionLossKind.Omission), string.Join("; ", deletionResult.Report.Diagnostics.Select(diagnostic => diagnostic.Code + " " + diagnostic.Location + " " + diagnostic.Message)));
        using var output = new MemoryStream(); destination.Save(output, new VisioSaveOptions { Format = VisioFileFormat.Vdx, LossPolicy = OfficeLossPolicy.Report });
        Assert.Empty(XDocument.Load(new MemoryStream(output.ToArray())).Descendants(Ns + "ForeignData"));
    }

    [Fact]
    public void DuplicatedShapesAndPagesKeepTheirOwnForeignContentAfterOriginalDeletion() {
        using var input = Fixture(false, false);
        var document = VisioLegacyRoutes.LoadXml(input).Value;
        var page = document.Pages[0];
        page.DuplicateShapes(new[] { page.Shapes[0] });
        page.ShapeList.RemoveAt(0);
        var duplicate = document.DuplicatePage(page);
        page.ShapeList.Clear();
        XDocument xml = XDocument.Load(new MemoryStream(document.ToVdx().Value));
        Assert.Equal(Pixel, Convert.FromBase64String(Assert.Single(xml.Descendants(Ns + "ForeignData")).Value));
        Assert.Equal("0.25", Assert.Single(xml.Descendants(Ns + "Foreign")).Element(Ns + "ImgOffsetX")!.Value);
        duplicate.ShapeList.Clear();
        using var archive = new ZipArchive(new MemoryStream(document.ToBytes()));
        Assert.DoesNotContain(archive.Entries, entry => entry.FullName.StartsWith("visio/media/foreign"));
    }

    private static MemoryStream Fixture(bool stencil, bool embedded) {
        var foreignShape = new XElement(Ns + "Shape", new XAttribute("ID", "2"), new XAttribute("Type", "Foreign"),
            new XElement(Ns + "XForm", new XElement(Ns + "PinX", 1), new XElement(Ns + "PinY", 1), new XElement(Ns + "Width", 2), new XElement(Ns + "Height", 1)),
            new XElement(Ns + "Foreign", new XElement(Ns + "ImgOffsetX", "0.25"), new XElement(Ns + "ImgOffsetY", "0.1"), new XElement(Ns + "ImgWidth", "2"), new XElement(Ns + "ImgHeight", "1")),
            new XElement(Ns + "ForeignData", new XAttribute("ForeignType", embedded ? "Object" : "Bitmap"), new XAttribute("CompressionType", "PNG"), Convert.ToBase64String(Pixel)));
        var shape = new XElement(Ns + "Shape", new XAttribute("ID", "1"), new XAttribute("Type", "Group"),
            new XElement(Ns + "XForm", new XElement(Ns + "PinX", 2), new XElement(Ns + "PinY", 2), new XElement(Ns + "Width", 3), new XElement(Ns + "Height", 3)),
            new XElement(Ns + "Text", "Original"), new XElement(Ns + "Shapes", foreignShape));
        var item = new XElement(Ns + (stencil ? "Master" : "Page"), new XAttribute("ID", "0"), new XAttribute("NameU", "Diagram"), new XElement(Ns + "Shapes", shape));
        var xml = new XDocument(new XElement(Ns + "VisioDocument", new XElement(Ns + (stencil ? "Masters" : "Pages"), item)));
        return new MemoryStream(Encoding.UTF8.GetBytes(xml.ToString(SaveOptions.DisableFormatting)));
    }
}
