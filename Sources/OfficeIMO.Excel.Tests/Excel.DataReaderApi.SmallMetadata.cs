using System.IO.Compression;
using System.Text;
using System.Xml;
using System.Xml.Linq;
using Xunit;

namespace OfficeIMO.Excel.Tests;

public partial class Excel {
    [Theory]
    [InlineData("utf-8")]
    [InlineData("utf-16")]
    [InlineData("utf-32")]
    public void SmallMetadataPreservesEncodingAndExtensionNames(string encodingName) {
        string path = CreateCompactFastPathWorkbook();
        try {
            const string entry = "xl/workbook.xml";
            XDocument workbook = XDocument.Parse(Encoding.UTF8.GetString(PackageEntries.ReadBytes(path, entry)));
            XNamespace ns = workbook.Root!.Name.Namespace;
            workbook.Root.Element(ns + "sheets")!.Element(ns + "sheet")!.SetAttributeValue("name", "Łódź 🚀");
            XNamespace extension = "urn:officeimo:metadata-test";
            workbook.Root.Add(new XAttribute(XNamespace.Xmlns + "customPrefix", extension.NamespaceName));
            workbook.Root.Add(new XElement(extension + "customElement", new XAttribute("customAttribute", "漢")));
            using var output = new MemoryStream();
            using (var writer = XmlWriter.Create(output, new XmlWriterSettings { Encoding = Encoding.GetEncoding(encodingName) })) {
                workbook.Save(writer);
            }
            PackageEntries.Replace(path, entry, output.ToArray());

            Assert.Equal(new[] { "Łódź 🚀" }, XlsxTabularWorkbook.ReadSheetNames(path, new ExcelReaderOptions()));
            Assert.Equal(new[] { "Łódź 🚀" }, ExcelDocument.GetSheetNames(path));
            AssertCompactNumericRows(path);
        } finally {
            File.Delete(path);
        }
    }

    [Fact]
    public void SmallMetadataStillRejectsDtdDeclarations() {
        string path = CreateCompactFastPathWorkbook();
        try {
            string xml = Encoding.UTF8.GetString(PackageEntries.ReadBytes(path, "xl/workbook.xml"));
            int declarationEnd = xml.StartsWith("<?xml", StringComparison.Ordinal)
                ? xml.IndexOf("?>", StringComparison.Ordinal) + 2 : 0;
            int rootStart = xml.IndexOf('<', declarationEnd);
            xml = xml.Insert(rootStart, "<!DOCTYPE workbook [<!ENTITY name 'unexpected'>]>");
            PackageEntries.Replace(path, "xl/workbook.xml", Encoding.UTF8.GetBytes(xml));
            Assert.Throws<XlsxTabularFastPathNotSupportedException>(() =>
                XlsxTabularWorkbook.ReadSheetNames(path, new ExcelReaderOptions()));
        } finally {
            File.Delete(path);
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SmallMetadataReadsDirectWorkbookPropertiesAndSheetsPastExtensions(bool strictNamespace) {
        string path = CreateCompactFastPathWorkbook();
        try {
            const string entry = "xl/workbook.xml";
            XDocument workbook = XDocument.Parse(Encoding.UTF8.GetString(PackageEntries.ReadBytes(path, entry)));
            XNamespace ns = workbook.Root!.Name.Namespace;
            XNamespace extension = "urn:officeimo:workbook-extension";
            workbook.Root.AddFirst(new XElement(extension + "container",
                new XElement(ns + "sheets", new XElement(ns + "sheet", new XAttribute("name", "Ignored")))));
            workbook.Root.AddFirst(new XElement(ns + "workbookPr", new XAttribute("date1904", "true")));
            if (strictNamespace) {
                XNamespace strict = "http://purl.oclc.org/ooxml/spreadsheetml/main";
                workbook.Root.Attribute("xmlns")?.Remove();
                foreach (XElement element in workbook.Descendants()) {
                    if (element.Name.Namespace == ns) {
                        element.Name = strict + element.Name.LocalName;
                    }
                }
            }
            PackageEntries.Replace(path, entry, Encoding.UTF8.GetBytes(workbook.ToString(SaveOptions.DisableFormatting)));
            // White space may separate an attribute name from its equals sign.
            foreach (string part in new[] { "_rels/.rels", "xl/_rels/workbook.xml.rels", "[Content_Types].xml" }) {
                string xml = Encoding.UTF8.GetString(PackageEntries.ReadBytes(path, part));
                PackageEntries.Replace(path, part, Encoding.UTF8.GetBytes(
                    xml.Replace("Type=\"", "Type             =\"")));
            }

            using XlsxTabularWorkbook native = XlsxTabularWorkbook.Open(path, new ExcelReaderOptions());
            Assert.Equal(ExcelDateSystem.NineteenFour, native.DateSystem);
            Assert.Equal(new[] { "Data" }, native.TableNames);
            Assert.Equal(new[] { "Data" }, ExcelDocument.GetSheetNames(path));
        } finally {
            File.Delete(path);
        }
    }
}

public class OpenXmlSmallPartTests {
    [Theory]
    [InlineData(false, false, false)]
    [InlineData(false, true, false)]
    [InlineData(true, false, false)]
    [InlineData(true, true, false)]
    [InlineData(true, false, true)]
    [InlineData(true, true, true)]
    public void PrefixFilteredPartReadsPreserveTheCompleteInput(bool prefetch, bool accept, bool filterPrefetch) {
        byte[] content = Enumerable.Range(0, 4097).Select(index => (byte)(index % 251)).ToArray();
        using var parts = OpenXmlPackagePartBufferReader.TryOpen(Package("xl/test.xml", content))!;
        int calls = 0;
        Func<byte[], int, bool> filter = (prefix, prefixLength) => {
            calls++;
            Assert.Equal(content.Take(256), prefix.Take(prefixLength));
            return accept;
        };
        if (prefetch) parts.BeginPrefetch("xl/test.xml", content.Length, default, filterPrefetch ? filter : null);
        bool accepted = parts.TryRead("xl/test.xml", content.Length, default, out byte[]? buffer, out int length,
            filterPrefetch ? null : filter);
        Assert.Equal(1, calls);
        Assert.Equal(accept, accepted);
        try {
            if (accept) {
                Assert.Equal(content.Length, length);
                Assert.Equal(content, buffer!.Take(length));
            } else {
                Assert.Null(buffer);
                Assert.Equal(0, length);
            }
        } finally {
            OpenXmlPartBufferPool.Return(buffer);
        }
        // A declined read consumes neither the package's lifetime nor future reads.
        Assert.True(parts.TryRead("xl/test.xml", content.Length, default, out buffer, out length));
        try { Assert.Equal(content, buffer!.Take(length)); }
        finally { OpenXmlPartBufferPool.Return(buffer); }
    }

    [Theory]
    [InlineData(0)]
    [InlineData(16)]
    [InlineData(4095)]
    [InlineData(4096)]
    [InlineData(4097)]
    public void PartReadsExcludeUnusedBufferCapacity(int length) {
        byte[] content = Enumerable.Range(0, length).Select(index => (byte)(index % 251)).ToArray();
        using var parts = OpenXmlPackagePartBufferReader.TryOpen(Package("xl/test.xml", content))!;
        using Stream part = parts.OpenPart("xl/test.xml", 4097);
        using var output = new MemoryStream();
        part.CopyTo(output);
        Assert.Equal(content, output.ToArray());
        Assert.Equal(-1, part.ReadByte());
    }

    [Theory]
    [InlineData(140)]
    [InlineData(4096)]
    public void BufferedPartsRejectTruncatedInput(int declaredLength) {
        byte[] package = Package("xl/test.xml", Enumerable.Repeat((byte)'x', 128).ToArray());
        int directory = -1;
        for (int offset = 0; offset <= package.Length - 46; offset++) {
            if (BitConverter.ToUInt32(package, offset) == 0x02014B50U) { directory = offset; break; }
        }
        Assert.True(directory >= 0);
        Array.Copy(BitConverter.GetBytes(declaredLength), 0, package, directory + 24, 4);
        using var parts = OpenXmlPackagePartBufferReader.TryOpen(package)!;
        Exception? error = Record.Exception(() => { using Stream part = parts.OpenPart("xl/test.xml", 4096); });
        Assert.True(error is InvalidDataException or EndOfStreamException, error?.ToString() ?? "The corrupt part was accepted.");
    }

    [Theory]
    [InlineData("xl/sheet-A_1.~.xml", "xl/sheet-A_1.~.xml")]
    [InlineData("xl/.../sheet.xml", "xl/.../sheet.xml")]
    [InlineData("xl/sheet one.xml", "xl/sheet%20one.xml")]
    [InlineData("xl/sheet%20one.xml", "xl/sheet one.xml")]
    [InlineData("xl/Żółć.xml", "xl/%C5%BB%C3%B3%C5%82%C4%87.xml")]
    [InlineData("xl/sheet%2520one.xml", "xl/sheet%2520one.xml")]
    public void CanonicalAndEncodedPartNamesResolveToTheirBytes(string storedName, string requestedName) {
        byte[] expected = Encoding.UTF8.GetBytes(storedName);
        using var parts = OpenXmlPackagePartBufferReader.TryOpen(Package(storedName, expected))!;
        using Stream part = parts.OpenPart(requestedName, 4096);
        using var output = new MemoryStream();
        part.CopyTo(output);
        Assert.Equal(expected, output.ToArray());
    }

    [Theory]
    [InlineData("xl/../sheet.xml")]
    [InlineData("xl/%2E%2E/sheet.xml")]
    [InlineData("xl//sheet.xml")]
    [InlineData("xl/bad%2.xml")]
    public void InvalidPartNamesAreStillRejected(string name) {
        Assert.Throws<OpenXmlPackagePartIndexException>(() =>
            OpenXmlPackagePartBufferReader.TryOpen(Package(name, new byte[] { 42 })));
    }

    [Fact]
    public void DisposedPooledPartCannotExposeReturnedBytes() {
        byte[] bytes = System.Buffers.ArrayPool<byte>.Shared.Rent(16);
        using var stream = new OpenXmlPooledPartStream(bytes, 1);
        stream.Dispose();
        Assert.Throws<ObjectDisposedException>(() => stream.ToArray());
        Assert.Throws<ObjectDisposedException>(() => stream.ReadByte());
    }

    private static byte[] Package(string name, byte[] content) {
        using var stream = new MemoryStream();
        using (var archive = new ZipArchive(stream, ZipArchiveMode.Create, leaveOpen: true)) {
            using Stream entry = archive.CreateEntry(name, CompressionLevel.Fastest).Open();
            entry.Write(content, 0, content.Length);
        }
        return stream.ToArray();
    }
}

public class OpenXmlReadNameTableTests {
    [Fact]
    public void UnknownNamesStayLocalWhileSchemaNamesCanBeReadConcurrently() {
        Parallel.For(0, 100, index => {
            var first = new OpenXmlReadNameTable();
            var second = new OpenXmlReadNameTable();
            string name = "custom-" + index;
            string atom = first.Add(name.ToCharArray(), 0, name.Length);
            Assert.Same(atom, first.Add(new string(name.ToCharArray())));
            Assert.Null(second.Get(name));
            Assert.Same(first.Add("workbook"), second.Add("workbook".ToCharArray(), 0, 8));
        });
    }
}
