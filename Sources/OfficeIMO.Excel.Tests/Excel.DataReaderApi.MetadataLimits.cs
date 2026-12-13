using System.Text;
using System.Xml.Linq;
using OfficeIMO.Excel.Xlsb.Package;
using Xunit;

namespace OfficeIMO.Excel.Tests;

public partial class Excel {
    [Fact]
    public void GetSheetNames_FallsBackToSdkForUnexpectedWorkbookContentType() {
        string path = CreateCompactFastPathWorkbook();
        try {
            const string entryName = "[Content_Types].xml";
            string contentTypes = Encoding.UTF8.GetString(PackageEntries.ReadBytes(path, entryName));
            string changed = contentTypes.Replace(
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml",
                "text/plain");
            Assert.NotEqual(contentTypes, changed);
            PackageEntries.Replace(path, entryName, Encoding.UTF8.GetBytes(changed));

            Assert.Throws<XlsxTabularFastPathNotSupportedException>(() =>
                XlsxTabularWorkbook.ReadSheetNames(path, new ExcelReaderOptions()));
            Assert.Equal(new[] { "Data" }, ExcelDocument.GetSheetNames(path));
        } finally {
            File.Delete(path);
        }
    }

    [Fact]
    public void GetSheetNames_SdkFallbackRejectsCaseInsensitiveDuplicates() {
        string path = Path.Combine(
            Path.GetTempPath(),
            $"OfficeIMO.Excel.MetadataDuplicateNames.{Guid.NewGuid():N}.xlsx");
        try {
            using (var document = ExcelDocument.Create(path)) {
                document.AddSheet("Data");
                document.AddSheet("Other");
                document.Save();
            }

            const string workbookEntry = "xl/workbook.xml";
            XDocument workbook = XDocument.Parse(
                Encoding.UTF8.GetString(PackageEntries.ReadBytes(path, workbookEntry)));
            XNamespace spreadsheet =
                "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
            XElement[] sheets = workbook.Root!
                .Element(spreadsheet + "sheets")!
                .Elements(spreadsheet + "sheet")
                .ToArray();
            Assert.Equal(2, sheets.Length);
            sheets[1].SetAttributeValue("name", "DATA");
            PackageEntries.Replace(
                path,
                workbookEntry,
                Encoding.UTF8.GetBytes(workbook.ToString(SaveOptions.DisableFormatting)));

            const string contentTypesEntry = "[Content_Types].xml";
            string contentTypes = Encoding.UTF8.GetString(PackageEntries.ReadBytes(path, contentTypesEntry));
            string changed = contentTypes.Replace(
                "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml",
                "text/plain");
            Assert.NotEqual(contentTypes, changed);
            PackageEntries.Replace(path, contentTypesEntry, Encoding.UTF8.GetBytes(changed));

            InvalidDataException exception = Assert.Throws<InvalidDataException>(() =>
                ExcelDocument.GetSheetNames(path));
            Assert.Contains("duplicate worksheet name 'DATA'", exception.Message, StringComparison.Ordinal);
        } finally {
            File.Delete(path);
        }
    }

    [Fact]
    public void OpenDataReader_SdkPathEnforcesWorksheetDefinitionLimit() {
        string xlsxPath = Path.Combine(
            Path.GetTempPath(),
            $"OfficeIMO.Excel.MetadataLimits.{Guid.NewGuid():N}.xlsx");
        string xlsmPath = Path.ChangeExtension(xlsxPath, ".xlsm");
        try {
            using (var document = ExcelDocument.Create(xlsxPath)) {
                document.AddSheet("First");
                document.AddSheet("Second");
                document.Save();
            }
            File.Move(xlsxPath, xlsmPath);

            OfficeInspectionResourceLimitException exception = Assert.Throws<OfficeInspectionResourceLimitException>(() =>
{ using var reader = ExcelDocument.OpenReader(
                    xlsmPath,
                    new ExcelReaderOptions { MaxWorksheets = 1 }); _ = reader.FieldCount; });
            Assert.Equal("excel", exception.Owner);
            Assert.Equal(nameof(ExcelReaderOptions.MaxWorksheets), exception.LimitName);
            Assert.Equal(1, exception.Maximum);
            Assert.Contains("1 worksheet definitions", exception.InnerException!.Message, StringComparison.Ordinal);
        } finally {
            File.Delete(xlsxPath);
            File.Delete(xlsmPath);
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void OpenDataReader_SdkFallbackEnforcesMetadataPartLimit(bool useBytes) {
        string path = CreateCompactFastPathWorkbook();
        try {
            const string entryName = "[Content_Types].xml";
            XDocument contentTypes = XDocument.Parse(
                Encoding.UTF8.GetString(PackageEntries.ReadBytes(path, entryName)));
            XNamespace contentTypeNamespace =
                "http://schemas.openxmlformats.org/package/2006/content-types";
            XElement workbookOverride = contentTypes.Root!
                .Elements(contentTypeNamespace + "Override")
                .Single(element => string.Equals(
                    (string?)element.Attribute("PartName"),
                    "/xl/workbook.xml",
                    StringComparison.Ordinal));
            workbookOverride.SetAttributeValue("ContentType", "text/plain");
            PackageEntries.Replace(
                path,
                entryName,
                Encoding.UTF8.GetBytes(contentTypes.ToString(SaveOptions.DisableFormatting)));

            var options = new ExcelReaderOptions { MaxMetadataPartBytes = 64 };
            OfficeInspectionResourceLimitException exception = useBytes
                ? Assert.Throws<OfficeInspectionResourceLimitException>(() =>
{ using var reader = ExcelDocument.OpenReader(File.ReadAllBytes(path), options); _ = reader.FieldCount; })
                : Assert.Throws<OfficeInspectionResourceLimitException>(() =>
{ using var reader = ExcelDocument.OpenReader(path, options); _ = reader.FieldCount; });
            Assert.Equal("excel", exception.Owner);
            Assert.Equal(nameof(ExcelReaderOptions.MaxMetadataPartBytes), exception.LimitName);
            Assert.Equal(options.MaxMetadataPartBytes, exception.Maximum);
            Assert.Contains("[Content_Types].xml", exception.InnerException!.Message, StringComparison.Ordinal);
            Assert.Contains("64 bytes", exception.InnerException!.Message, StringComparison.Ordinal);
        } finally {
            File.Delete(path);
        }
    }

    [Fact]
    public void WorkbookReaderRejectsTruncatedMetadataWithinTheConfiguredLimit() {
        string path = CreateCompactFastPathWorkbook();
        try {
            const string partName = "[Content_Types].xml";
            byte[] contentTypes = PackageEntries.ReadBytes(path, partName);
            byte[] package = File.ReadAllBytes(path);
            OpenXmlPartLengthTests.SetDeclaredLength(package, partName, contentTypes.Length - 4);
            var options = new ExcelReaderOptions { MaxMetadataPartBytes = contentTypes.Length - 1 };

            Exception? error = Record.Exception(() => ExcelDocumentReader.Open(package, options).Dispose());
            // .NET 11 checks the part's CRC and reports the truncation before the XML is parsed.
            Assert.True(error is IOException { InnerException: System.Xml.XmlException or InvalidDataException }
                || (error != null && ExcelPackagePartLengthFailure.Is(error)),
                error?.ToString() ?? "The workbook opened with a truncated content-types catalog.");
        } finally {
            File.Delete(path);
        }
    }

    [Theory]
    [InlineData(0)]
    [InlineData(32)]
    public void XlsbBootstrapMetadataLimitCountsEncodedBytes(long declaredLength) {
        byte[] xml = Encoding.UTF8.GetBytes("<root>" + new string('\u00e9', 40) + "</root>");
        Assert.True(xml.Length > 64);
        using var stream = new NonSeekableReadStream(xml);

        InvalidDataException exception = Assert.Throws<InvalidDataException>(() =>
            XlsbPackageDetector.LoadBoundedXml(stream, maximumBytes: 64, declaredLength));

        Assert.Contains("64 bytes", exception.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void XlsbBootstrapMetadataUnderstatedPartLengthStillParsesTheWholePart() {
        byte[] xml = Encoding.UTF8.GetBytes("<root><a>first</a><b>second</b></root>");
        using var stream = new NonSeekableReadStream(xml);

        XDocument document = XlsbPackageDetector.LoadBoundedXml(stream, maximumBytes: 1024, declaredLength: 10);

        Assert.Equal("second", (string?)document.Root!.Element("b"));
    }

    [Fact]
    public void OpenDataReader_RejectsOversizedWorkbookPartBeforeSdkDomMaterialization() {
        string xlsxPath = CreateCompactFastPathWorkbook();
        string xlsmPath = Path.ChangeExtension(xlsxPath, ".xlsm");
        try {
            File.Move(xlsxPath, xlsmPath);
            const string entryName = "xl/workbook.xml";
            byte[] workbookXml = PackageEntries.ReadBytes(xlsmPath, entryName);
            int maxMetadataPartBytes = Math.Max(
                PackageEntries.ReadBytes(xlsmPath, "[Content_Types].xml").Length,
                workbookXml.Length) + 256;
            byte[] oversizedMalformedXml = new byte[maxMetadataPartBytes + 1];
            Buffer.BlockCopy(workbookXml, 0, oversizedMalformedXml, 0, workbookXml.Length);
            for (int index = workbookXml.Length; index < oversizedMalformedXml.Length; index++) {
                oversizedMalformedXml[index] = (byte)'<';
            }
            PackageEntries.Replace(xlsmPath, entryName, oversizedMalformedXml);

            var options = new ExcelReaderOptions { MaxMetadataPartBytes = maxMetadataPartBytes };
            OfficeInspectionResourceLimitException exception = Assert.Throws<OfficeInspectionResourceLimitException>(() =>
{ using var reader = ExcelDocument.OpenReader(xlsmPath, options); _ = reader.FieldCount; });

            Assert.Equal("excel", exception.Owner);
            Assert.Equal(nameof(ExcelReaderOptions.MaxMetadataPartBytes), exception.LimitName);
            Assert.Equal(options.MaxMetadataPartBytes, exception.Maximum);
            Assert.Contains("xl/workbook.xml", exception.InnerException!.Message, StringComparison.Ordinal);
            Assert.Contains($"{maxMetadataPartBytes} bytes", exception.InnerException!.Message, StringComparison.Ordinal);
        } finally {
            File.Delete(xlsxPath);
            File.Delete(xlsmPath);
        }
    }

    private sealed class NonSeekableReadStream : Stream {
        private readonly MemoryStream _inner;

        internal NonSeekableReadStream(byte[] bytes) {
            _inner = new MemoryStream(bytes, writable: false);
        }

        public override bool CanRead => true;
        public override bool CanSeek => false;
        public override bool CanWrite => false;
        public override long Length => throw new NotSupportedException();
        public override long Position {
            get => throw new NotSupportedException();
            set => throw new NotSupportedException();
        }

        public override void Flush() { }
        public override int Read(byte[] buffer, int offset, int count) =>
            _inner.Read(buffer, offset, count);
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();

        protected override void Dispose(bool disposing) {
            if (disposing) {
                _inner.Dispose();
            }
            base.Dispose(disposing);
        }
    }
}
