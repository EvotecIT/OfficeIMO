using System.Xml;
using OfficeIMO.Core.Internal.OpenXml;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class OfficeOpcPackageTests {
    [Fact]
    public void OpenXmlKeepsBufferOwnershipWhenReaderConstructionFails() {
        byte[] catalog = Encoding.UTF8.GetBytes(
            "<Types xmlns='http://schemas.openxmlformats.org/package/2006/content-types'>" +
            "<Default Extension='xml' ContentType='application/xml'/></Types>");
        byte[] truncatedUtf16 = { 0xFF, 0xFE, 0x3C };
        byte[]? rented = null;
        using var package = OfficeOpcPackage.OpenFromParts(new[] { "[Content_Types].xml", "part.xml" }, 2,
            ReadMember, _ => null, validateMetadata: false);

        OfficePooledBytes content = default;
        OfficePooledBytes reclaimed = default;
        try {
            XmlException error = Assert.Throws<XmlException>(() => package.OpenXml("/part.xml", out content));
            Assert.Contains("not valid UTF-16", error.Message);
#if NET8_0_OR_GREATER && !OFFICEIMO_NETSTANDARD_COMPATIBILITY
            // Only modern Core builds pool arrays. Rent from the same bucket after the failed handoff.
            reclaimed = OfficePooledBytes.Rent(truncatedUtf16.Length);
            Assert.Same(rented, reclaimed.Array);
#endif
            Assert.Null(content.Array);
        } finally {
            if (!ReferenceEquals(content.Array, reclaimed.Array)) content.Dispose();
            reclaimed.Dispose();
        }

        OfficePooledBytes ReadMember(string name) {
            byte[] data = name == "part.xml" ? truncatedUtf16 : catalog;
            OfficePooledBytes bytes = OfficePooledBytes.Rent(data.Length);
            data.CopyTo(bytes.Array, 0);
            if (name == "part.xml") rented = bytes.Array;
            return bytes;
        }
    }
}
