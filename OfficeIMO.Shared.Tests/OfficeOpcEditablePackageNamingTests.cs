using OfficeIMO.Core.Internal.OpenXml;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class OfficeOpcEditablePackageNamingTests {
    [Fact]
    public void FreePartNameKeepsTheRequestedNameUntilItIsTakenThenSkipsTakenNumbers() {
        using OfficeOpcEditablePackage package = OfficeOpcEditablePackage.Create();
        Assert.Equal("/word/header.xml", package.FreePartName("/word/header", ".xml"));

        package.CreateBinaryPart("/word/header.xml", "application/xml", Array.Empty<byte>());
        package.CreateBinaryPart("/word/header2.xml", "application/xml", Array.Empty<byte>());

        Assert.Equal("/word/header3.xml", package.FreePartName("/word/header", ".xml"));
        Assert.Equal("/word/header1.xml", package.FreePartName("/word/header", ".xml", firstNumber: 1));
    }

    [Fact]
    public void NumberedPartNameAlwaysNumbersAndComparesNamesAsPartIdentities() {
        using OfficeOpcEditablePackage package = OfficeOpcEditablePackage.Create();
        Assert.Equal("/word/charts/chart1.xml", package.NumberedPartName("/word/charts/chart", ".xml"));

        package.CreateBinaryPart("/word/charts/Chart1.xml", "application/xml", Array.Empty<byte>());

        Assert.Equal("/word/charts/chart2.xml", package.NumberedPartName("/word/charts/chart", ".xml"));
    }

    [Fact]
    public void RandomRelationshipIdsAreDistinctValidIds() {
        string first = OfficeOpcEditablePackage.RandomRelationshipId();
        string second = OfficeOpcEditablePackage.RandomRelationshipId();

        Assert.Matches("^R[0-9a-f]{16}$", first);
        Assert.NotEqual(first, second);
    }

    [Fact]
    public void ReadRelationshipsListsUsableRelationshipsInOrderWithResolvedTargets() {
        using OfficeOpcEditablePackage package = OfficeOpcEditablePackage.Create();
        Assert.Empty(package.ReadRelationships("/word/document.xml"));

        byte[] relationships = Encoding.UTF8.GetBytes(
            "<Relationships xmlns='http://schemas.openxmlformats.org/package/2006/relationships'>" +
            "<Relationship Id='rId2' Type='http://purl.oclc.org/ooxml/officeDocument/relationships/image' Target='media/image1.png'/>" +
            "<Relationship Type='http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles' Target='styles.xml'/>" +
            "<Relationship Id='rId3' Target='settings.xml'/>" +
            "<Relationship Id='rId1' Type='http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink' Target='https://example.com/a?b' TargetMode='External'/>" +
            "<Relationship Id='rId4' Type='http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer'/>" +
            "</Relationships>");
        package.CreateBinaryPart("/word/_rels/document.xml.rels", null, relationships);

        List<OfficeOpcRelationship> read = package.ReadRelationships("/word/document.xml");

        Assert.Equal(new[] { "rId2", "rId1", "rId4" }, read.Select(relationship => relationship.Id));
        Assert.Equal(OfficeOpcRelationshipTypes.Image, read[0].Type);
        Assert.Equal("/word/media/image1.png", read[0].TargetPartName);
        Assert.True(read[1].IsExternal);
        Assert.Equal("https://example.com/a?b", read[1].Target);
        Assert.Null(read[1].TargetPartName);
        Assert.Equal(string.Empty, read[2].Target);
        Assert.Null(read[2].TargetPartName);
    }
}
