using System.Text;
using System.Xml;
using Xunit;

namespace OfficeIMO.Excel.Tests;

public partial class Excel {
    [Fact]
    public void OpenDataReader_ReadsCanonicalDenseRowsWhenValidatedRowShapeChanges() {
        string path = CreateCompactFastPathWorkbook();
        try {
            const string entryName = "xl/worksheets/sheet1.xml";
            string worksheetXml = Encoding.UTF8.GetString(PackageEntries.ReadBytes(path, entryName));
            string canonicalXml = worksheetXml.Replace(" t=\"n\"", string.Empty);
            string changedRowXml = canonicalXml.Replace(
                "<row r=\"3\"",
                "<row customFormat=\"1\" r=\"3\"");
            Assert.NotEqual(canonicalXml, changedRowXml);
            PackageEntries.Replace(path, entryName, Encoding.UTF8.GetBytes(changedRowXml));

            AssertCompactNumericRows(path);
        } finally {
            File.Delete(path);
        }
    }

    [Fact]
    public void OpenDataReader_ValidatesMarkupBetweenCanonicalDenseRows() {
        string path = CreateCompactFastPathWorkbook();
        try {
            const string entryName = "xl/worksheets/sheet1.xml";
            string worksheetXml = Encoding.UTF8.GetString(PackageEntries.ReadBytes(path, entryName));
            string canonicalXml = worksheetXml.Replace(" t=\"n\"", string.Empty);
            string validXml = canonicalXml.Replace(
                "<row r=\"3\"",
                "<!--validated boundary--><row r=\"3\"");
            Assert.NotEqual(canonicalXml, validXml);
            PackageEntries.Replace(path, entryName, Encoding.UTF8.GetBytes(validXml));
            AssertCompactNumericRows(path);

            string malformedXml = canonicalXml.Replace(
                "<row r=\"3\"",
                "<!--invalid--comment--><row r=\"3\"");
            PackageEntries.Replace(path, entryName, Encoding.UTF8.GetBytes(malformedXml));
            Assert.Throws<XmlException>(() => { using var reader = ExcelDocument.OpenReader(path); _ = reader.FieldCount; });
        } finally {
            File.Delete(path);
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void OpenDataReader_AcceptsValidatedMarkupBeforeIndexedRowEnd(bool emptyRow) {
        string path = CreateCompactFastPathWorkbook();
        try {
            const string entryName = "xl/worksheets/sheet1.xml";
            string worksheetXml = Encoding.UTF8.GetString(PackageEntries.ReadBytes(path, entryName));
            string canonicalXml = worksheetXml.Replace(" t=\"n\"", string.Empty);
            string markedXml = InsertMarkupBeforeThirdRowEnd(
                canonicalXml,
                "<!--validated row boundary-->",
                emptyRow);
            PackageEntries.Replace(path, entryName, Encoding.UTF8.GetBytes(markedXml));

            using var reader = ExcelDocument.OpenReader(path);
            while (reader.Read()) {
            }
        } finally {
            File.Delete(path);
        }
    }

    [Theory]
    [InlineData(false, "<!--invalid--comment-->")]
    [InlineData(true, "<!--invalid--comment-->")]
    [InlineData(false, "<?xml version=\"1.0\"?>")]
    [InlineData(true, "<?xml version=\"1.0\"?>")]
    public void OpenDataReader_RejectsMalformedMarkupBeforeIndexedRowEnd(
        bool emptyRow,
        string malformedMarkup) {
        string path = CreateCompactFastPathWorkbook();
        try {
            const string entryName = "xl/worksheets/sheet1.xml";
            string worksheetXml = Encoding.UTF8.GetString(PackageEntries.ReadBytes(path, entryName));
            string canonicalXml = worksheetXml.Replace(" t=\"n\"", string.Empty);
            string malformedXml = InsertMarkupBeforeThirdRowEnd(
                canonicalXml,
                malformedMarkup,
                emptyRow);
            PackageEntries.Replace(path, entryName, Encoding.UTF8.GetBytes(malformedXml));

            Assert.Throws<XmlException>(() => { using var reader = ExcelDocument.OpenReader(path); _ = reader.FieldCount; });
        } finally {
            File.Delete(path);
        }
    }

    [Fact]
    public void OpenDataReader_RejectsDuplicateCellAttributesOnCompactFastPath() {
        string path = CreateCompactFastPathWorkbook();
        try {
            const string entryName = "xl/worksheets/sheet1.xml";
            string worksheetXml = Encoding.UTF8.GetString(PackageEntries.ReadBytes(path, entryName));
            string malformedXml = worksheetXml.Replace(
                "r=\"A2\"",
                "r=\"A2\" r=\"A2\"");
            Assert.NotEqual(worksheetXml, malformedXml);
            PackageEntries.Replace(path, entryName, Encoding.UTF8.GetBytes(malformedXml));

            Assert.Throws<XmlException>(() => { using var reader = ExcelDocument.OpenReader(path); _ = reader.FieldCount; });
        } finally {
            File.Delete(path);
        }
    }

    [Fact]
    public void OpenDataReader_RejectsMalformedCommentInsideFastValidatedSheetData() {
        string path = CreateCompactFastPathWorkbook();
        try {
            const string entryName = "xl/worksheets/sheet1.xml";
            string worksheetXml = Encoding.UTF8.GetString(PackageEntries.ReadBytes(path, entryName));
            string malformedXml = worksheetXml.Replace(
                "</sheetData>",
                "<!--invalid--comment--></sheetData>");
            Assert.NotEqual(worksheetXml, malformedXml);
            PackageEntries.Replace(path, entryName, Encoding.UTF8.GetBytes(malformedXml));

            Assert.Throws<XmlException>(() => { using var reader = ExcelDocument.OpenReader(path); _ = reader.FieldCount; });
        } finally {
            File.Delete(path);
        }
    }

    [Fact]
    public void OpenDataReader_RejectsUnboundNamespacePrefixOutsideSheetData() {
        string path = CreateCompactFastPathWorkbook();
        try {
            const string entryName = "xl/worksheets/sheet1.xml";
            string worksheetXml = Encoding.UTF8.GetString(PackageEntries.ReadBytes(path, entryName));
            string malformedXml = worksheetXml.Replace(
                "<sheetData>",
                "<sheetData bad:attribute=\"value\">");
            Assert.NotEqual(worksheetXml, malformedXml);
            PackageEntries.Replace(path, entryName, Encoding.UTF8.GetBytes(malformedXml));

            Assert.Throws<XmlException>(() => { using var reader = ExcelDocument.OpenReader(path); _ = reader.FieldCount; });
        } finally {
            File.Delete(path);
        }
    }

    [Fact]
    public void OpenDataReader_RejectsMalformedXmlDeclarationOnCompactFastPath() {
        string path = CreateCompactFastPathWorkbook();
        try {
            const string entryName = "xl/worksheets/sheet1.xml";
            string worksheetXml = Encoding.UTF8.GetString(PackageEntries.ReadBytes(path, entryName));
            int declarationEnd = worksheetXml.IndexOf("?>", StringComparison.Ordinal);
            Assert.StartsWith("<?xml", worksheetXml, StringComparison.Ordinal);
            Assert.True(declarationEnd > 0);
            string malformedXml = "<?xml?>" + worksheetXml.Substring(declarationEnd + 2);
            PackageEntries.Replace(path, entryName, Encoding.UTF8.GetBytes(malformedXml));

            Assert.Throws<XmlException>(() => { using var reader = ExcelDocument.OpenReader(path); _ = reader.FieldCount; });
        } finally {
            File.Delete(path);
        }
    }

    [Theory]
    [InlineData("UTF-16")]
    [InlineData("bogus")]
    public void OpenDataReader_RejectsIncompatibleXmlDeclarationEncodingOnCompactFastPath(
        string encodingName) {
        string path = CreateCompactFastPathWorkbook();
        try {
            const string entryName = "xl/worksheets/sheet1.xml";
            string worksheetXml = Encoding.UTF8.GetString(PackageEntries.ReadBytes(path, entryName));
            const string encodingMarker = "encoding=\"";
            int valueStart = worksheetXml.IndexOf(encodingMarker, StringComparison.Ordinal)
                + encodingMarker.Length;
            Assert.True(valueStart >= encodingMarker.Length);
            int valueEnd = worksheetXml.IndexOf('"', valueStart);
            Assert.True(valueEnd > valueStart);
            string malformedXml = worksheetXml.Substring(0, valueStart)
                + encodingName
                + worksheetXml.Substring(valueEnd);
            PackageEntries.Replace(path, entryName, Encoding.UTF8.GetBytes(malformedXml));

            Assert.Throws<XmlException>(() => { using var reader = ExcelDocument.OpenReader(path); _ = reader.FieldCount; });
        } finally {
            File.Delete(path);
        }
    }

    [Fact]
    public void OpenDataReader_RejectsAdjacentCellAttributesOnCompactFastPath() {
        string path = CreateCompactFastPathWorkbook();
        try {
            const string entryName = "xl/worksheets/sheet1.xml";
            string worksheetXml = Encoding.UTF8.GetString(PackageEntries.ReadBytes(path, entryName));
            string malformedXml = worksheetXml.Replace(
                "r=\"A2\" t=\"n\"",
                "r=\"A2\"t=\"n\"");
            Assert.NotEqual(worksheetXml, malformedXml);
            PackageEntries.Replace(path, entryName, Encoding.UTF8.GetBytes(malformedXml));

            Assert.Throws<XmlException>(() => { using var reader = ExcelDocument.OpenReader(path); _ = reader.FieldCount; });
        } finally {
            File.Delete(path);
        }
    }

    [Theory]
    [InlineData("<row", "< row")]
    [InlineData("</row>", "</ row>")]
    public void OpenDataReader_RejectsWhitespaceInsideRowTagOpeners(
        string validToken,
        string malformedToken) {
        string path = CreateCompactFastPathWorkbook();
        try {
            const string entryName = "xl/worksheets/sheet1.xml";
            string worksheetXml = Encoding.UTF8.GetString(PackageEntries.ReadBytes(path, entryName));
            string malformedXml = worksheetXml.Replace(
                validToken,
                malformedToken);
            Assert.NotEqual(worksheetXml, malformedXml);
            PackageEntries.Replace(path, entryName, Encoding.UTF8.GetBytes(malformedXml));

            Assert.Throws<XmlException>(() => { using var reader = ExcelDocument.OpenReader(path); _ = reader.FieldCount; });
        } finally {
            File.Delete(path);
        }
    }

    [Fact]
    public void OpenDataReader_RejectsUnboundNamespacePrefixOnIndexedRow() {
        string path = CreateCompactFastPathWorkbook();
        try {
            const string entryName = "xl/worksheets/sheet1.xml";
            string worksheetXml = Encoding.UTF8.GetString(PackageEntries.ReadBytes(path, entryName));
            string malformedXml = worksheetXml.Replace(
                "<row r=\"2\"",
                "<row bad:x=\"1\" r=\"2\"");
            Assert.NotEqual(worksheetXml, malformedXml);
            PackageEntries.Replace(path, entryName, Encoding.UTF8.GetBytes(malformedXml));

            Assert.Throws<XmlException>(() => { using var reader = ExcelDocument.OpenReader(path); _ = reader.FieldCount; });
        } finally {
            File.Delete(path);
        }
    }

    [Theory]
    [InlineData("http://www.w3.org/XML/1998/namespace")]
    [InlineData("http://www.w3.org/2000/xmlns/")]
    public void OpenDataReader_RejectsReservedNamespaceBindings(string namespaceUri) {
        string path = CreateCompactFastPathWorkbook();
        try {
            const string entryName = "xl/worksheets/sheet1.xml";
            string worksheetXml = Encoding.UTF8.GetString(PackageEntries.ReadBytes(path, entryName));
            string malformedXml = worksheetXml.Replace(
                "<worksheet ",
                $"<worksheet xmlns:p=\"{namespaceUri}\" ");
            Assert.NotEqual(worksheetXml, malformedXml);
            PackageEntries.Replace(path, entryName, Encoding.UTF8.GetBytes(malformedXml));

            Assert.Throws<XmlException>(() => { using var reader = ExcelDocument.OpenReader(path); _ = reader.FieldCount; });
        } finally {
            File.Delete(path);
        }
    }

    [Theory]
    [InlineData("]]>", 0)]
    [InlineData("]]>", 14)]
    [InlineData("]]>", 15)]
    [InlineData("\ufffe", 0)]
    [InlineData("\ufffe", 14)]
    [InlineData("\ufffe", 15)]
    [InlineData("\uffff", 0)]
    [InlineData("\uffff", 14)]
    [InlineData("\uffff", 15)]
    public void OpenDataReader_RejectsForbiddenXmlTextInsideFastValidatedCell(string forbiddenText, int byteAlignment) {
        string path = CreateCompactFastPathWorkbook();
        try {
            const string entryName = "xl/worksheets/sheet1.xml";
            const string prefix = "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><sheetData>"
                + "<row><c t=\"inlineStr\"><is><t>Value</t></is></c></row>"
                + "<row><c t=\"inlineStr\"><is><t>";
            string padding = new string('x', (byteAlignment - prefix.Length % 16 + 16) % 16);
            string validText = forbiddenText.Length == 1 ? "\ufffd" : "]]x";
            string value = padding + validText + new string('y', 32);
            string validXml = prefix + value + "</t></is></c></row></sheetData></worksheet>";
            PackageEntries.Replace(path, entryName, Encoding.UTF8.GetBytes(validXml));
            using (var reader = ExcelDocument.OpenReader(path)) {
                Assert.True(reader.Read());
#if NET8_0_OR_GREATER
                Assert.True(reader.TryGetUtf8Text(0, out _));
#endif
                Assert.Equal(value, reader.GetString(0));
                Assert.False(reader.Read());
            }

            PackageEntries.Replace(path, entryName, Encoding.UTF8.GetBytes(validXml.Replace(validText, forbiddenText)));
            Assert.Throws<XmlException>(() => { using var reader = ExcelDocument.OpenReader(path); _ = reader.FieldCount; });
        } finally {
            File.Delete(path);
        }
    }

    [Theory]
    [InlineData("p:")]
    [InlineData("p:1value")]
    [InlineData("p:value:extra")]
    public void OpenDataReader_RejectsMalformedPrefixedAttributeNames(string attributeName) {
        string path = CreateCompactFastPathWorkbook();
        try {
            const string entryName = "xl/worksheets/sheet1.xml";
            string worksheetXml = Encoding.UTF8.GetString(PackageEntries.ReadBytes(path, entryName));
            string malformedXml = worksheetXml
                .Replace(
                    "<worksheet ",
                    "<worksheet xmlns:p=\"urn:officeimo:test\" ")
                .Replace(
                    "<row r=\"2\"",
                    $"<row {attributeName}=\"value\" r=\"2\"");
            Assert.NotEqual(worksheetXml, malformedXml);
            PackageEntries.Replace(path, entryName, Encoding.UTF8.GetBytes(malformedXml));

            Assert.Throws<XmlException>(() => { using var reader = ExcelDocument.OpenReader(path); _ = reader.FieldCount; });
        } finally {
            File.Delete(path);
        }
    }

    [Theory]
    [InlineData("urn:officeimo:test", "urn:officeimo:test")]
    [InlineData("urn:officeimo:test'a", "urn:officeimo:test&apos;a")]
    public void OpenDataReader_RejectsDuplicateExpandedNamespaceAttributes(string firstNamespace, string secondNamespace) {
        string path = CreateCompactFastPathWorkbook();
        try {
            const string entryName = "xl/worksheets/sheet1.xml";
            var xml = new StringBuilder(
                "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\""
                + $" xmlns:p=\"{firstNamespace}\" xmlns:q=\"{secondNamespace}\"><sheetData>"
                + "<row><c t=\"inlineStr\"><is><t>Value</t></is></c></row>");
            string padding = new string('x', 320);
            for (int row = 0; row < 6_000; row++) {
                xml.Append(row == 0 ? "<row p:value=\"one\" q:value=\"two\">" : "<row>");
                xml.Append("<c t=\"inlineStr\"><is><t>").Append(padding).Append("</t></is></c></row>");
            }
            xml.Append("</sheetData></worksheet>");
            PackageEntries.Replace(path, entryName, Encoding.UTF8.GetBytes(xml.ToString()));

            // The row with the duplicate attribute is reported by the read that reaches it, or before the first row
            // when the worksheet is validated first.
            Assert.Throws<XmlException>(() => { using var reader = ExcelDocument.OpenReader(path); while (reader.Read()) { } });
            Assert.Throws<XmlException>(() => {
                using var reader = ExcelDocument.OpenReader(path, new ExcelReaderOptions { ValidateWorksheetBeforeFirstRow = true });
                _ = reader.FieldCount;
            });
        } finally {
            File.Delete(path);
        }
    }

    [Fact]
    public void OpenDataReader_RejectsCharacterDataBeforeWorksheetRoot() {
        string path = CreateCompactFastPathWorkbook();
        try {
            const string entryName = "xl/worksheets/sheet1.xml";
            string worksheetXml = Encoding.UTF8.GetString(PackageEntries.ReadBytes(path, entryName));
            int rootStart = worksheetXml.IndexOf("<worksheet", StringComparison.Ordinal);
            Assert.True(rootStart > 0);
            string malformedXml = worksheetXml.Insert(rootStart, "junk");
            PackageEntries.Replace(path, entryName, Encoding.UTF8.GetBytes(malformedXml));

            Assert.Throws<XmlException>(() => { using var reader = ExcelDocument.OpenReader(path); _ = reader.FieldCount; });
        } finally {
            File.Delete(path);
        }
    }

    private static string CreateCompactFastPathWorkbook() {
        string path = Path.Combine(
            Path.GetTempPath(),
            $"OfficeIMO.Excel.FastPathValidation.{Guid.NewGuid():N}.xlsx");
        using (var document = ExcelDocument.Create(path)) {
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).SetValue("Value");
            sheet.Cell(2, 1).SetValue(42);
            sheet.Cell(3, 1).SetValue(43);
            document.Save();
        }
        return path;
    }

    private static void AssertCompactNumericRows(string path) {
        using var reader = ExcelDocument.OpenReader(path);
        Assert.True(reader.Read());
        Assert.Equal(42, reader.GetInt32(0));
        Assert.True(reader.Read());
        Assert.Equal(43, reader.GetInt32(0));
        Assert.False(reader.Read());
    }

    private static string InsertMarkupBeforeThirdRowEnd(
        string worksheetXml,
        string markup,
        bool emptyRow) {
        int rowStart = worksheetXml.IndexOf("<row r=\"3\"", StringComparison.Ordinal);
        Assert.True(rowStart >= 0);
        int contentStart = worksheetXml.IndexOf('>', rowStart) + 1;
        Assert.True(contentStart > rowStart);
        int rowEnd = worksheetXml.IndexOf("</row>", contentStart, StringComparison.Ordinal);
        Assert.True(rowEnd >= contentStart);
        string rowContent = emptyRow
            ? string.Empty
            : worksheetXml.Substring(contentStart, rowEnd - contentStart);
        return worksheetXml.Substring(0, contentStart)
            + rowContent
            + markup
            + worksheetXml.Substring(rowEnd);
    }
}
