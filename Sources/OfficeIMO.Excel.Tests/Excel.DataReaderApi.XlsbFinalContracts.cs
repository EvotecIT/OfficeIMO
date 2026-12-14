using System.Data.Common;
using System.Xml.Linq;
using Xunit;

namespace OfficeIMO.Excel.Tests;

public partial class Excel {
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void XlsbReadersRejectDeclaredGradientStopsWithoutPayload(
        bool useEditableReader) {
        string path = Path.Combine(
            Path.GetTempPath(),
            $"OfficeIMO.Excel.MissingGradientStops.{Guid.NewGuid():N}.xlsb");
        File.Copy(GetDataReaderXlsbFixture("basic-values-formula.xlsb"), path);
        try {
            ReplaceFirstXlsbRecordPayload(
                path,
                "xl/styles.bin",
                recordType: 45,
                data => {
                    byte[] mutated = (byte[])data.Clone();
                    Assert.True(mutated.Length >= 68);
                    WriteUInt32LittleEndian(mutated, 64, 1);
                    return mutated;
                });

            Exception exception = AssertXlsbReaderRejects(
                path,
                useEditableReader);

            Assert.Contains("BrtFill", exception.Message, StringComparison.Ordinal);
            Assert.Contains("truncated", exception.Message, StringComparison.OrdinalIgnoreCase);
        } finally {
            File.Delete(path);
        }
    }

    [Theory]
    [InlineData(617, false)]
    [InlineData(617, true)]
    [InlineData(626, false)]
    [InlineData(626, true)]
    public void XlsbReadersRejectMissingCustomNumberFormatReferences(
        int collectionBeginType,
        bool useEditableReader) {
        string path = Path.Combine(
            Path.GetTempPath(),
            $"OfficeIMO.Excel.MissingNumberFormat.{Guid.NewGuid():N}.xlsb");
        File.Copy(GetDataReaderXlsbFixture("basic-values-formula.xlsb"), path);
        try {
            ReplaceFirstXlsbRecordPayloadAfter(
                path,
                "xl/styles.bin",
                collectionBeginType,
                recordType: 47,
                data => {
                    byte[] mutated = (byte[])data.Clone();
                    Assert.True(mutated.Length >= 4);
                    mutated[2] = 164;
                    mutated[3] = 0;
                    return mutated;
                });

            Exception exception = AssertXlsbReaderRejects(
                path,
                useEditableReader);

            Assert.Contains(
                "missing custom number format 164",
                exception.Message,
                StringComparison.OrdinalIgnoreCase);
        } finally {
            File.Delete(path);
        }
    }

    [Theory]
    [InlineData("styles", false)]
    [InlineData("styles", true)]
    [InlineData("sharedStrings", false)]
    [InlineData("sharedStrings", true)]
    public void XlsbReadersRejectExternalSingletonMetadataRelationships(
        string relationshipSuffix,
        bool useEditableReader) {
        string path = Path.Combine(
            Path.GetTempPath(),
            $"OfficeIMO.Excel.ExternalMetadata.{Guid.NewGuid():N}.xlsb");
        File.Copy(GetDataReaderXlsbFixture("basic-values-formula.xlsb"), path);
        try {
            MakeWorkbookRelationshipExternal(path, relationshipSuffix);

            Exception exception = AssertXlsbReaderRejects(
                path,
                useEditableReader);

            Assert.Contains("external", exception.Message, StringComparison.OrdinalIgnoreCase);
            Assert.Contains(
                relationshipSuffix == "styles" ? "styles" : "shared-string",
                exception.Message,
                StringComparison.OrdinalIgnoreCase);
        } finally {
            File.Delete(path);
        }
    }

    [Fact]
    public void OpenDataReader_XlsbRejectsUnrelatedInternalSheetRelationship() {
        string path = CreateTwoSheetXlsb();
        try {
            ChangeWorksheetRelationshipType(
                path,
                worksheetOccurrence: 1,
                relationshipSuffix: "image");

            OfficeInvalidFileException exception = Assert.Throws<OfficeInvalidFileException>(
                () => { using var reader = ExcelDocument.OpenReader(path); _ = reader.FieldCount; });

            Assert.Equal(OfficeLimitOwners.Excel, exception.Owner);
            Assert.Contains(
                "unrelated internal relationship",
                exception.Message,
                StringComparison.OrdinalIgnoreCase);
        } finally {
            File.Delete(path);
        }
    }

    [Fact]
    public void OpenDataReader_XlsbSkipsLegitimateNonWorksheetSheetRelationship() {
        string path = CreateTwoSheetXlsb();
        try {
            ChangeWorksheetRelationshipType(
                path,
                worksheetOccurrence: 1,
                relationshipSuffix: "chartsheet");

            using DbDataReader reader = ExcelDocument.OpenReader(path);
            Assert.True(reader.Read());
            Assert.Equal("Ready", reader.GetString(0));
            Assert.False(reader.NextResult());
        } finally {
            File.Delete(path);
        }
    }

    [Fact]
    public void OpenDataReader_XlsbIgnoresStaleWideDimensionForPopulatedSheet() {
        string path = Path.Combine(
            Path.GetTempPath(),
            $"OfficeIMO.Excel.StaleWideDimension.{Guid.NewGuid():N}.xlsb");
        try {
            using (ExcelDocument document = ExcelDocument.Create()) {
                ExcelSheet sheet = document.AddSheet("Data");
                sheet.Cell(1, 1).Value("Name");
                sheet.Cell(1, 2).Value("Amount");
                sheet.Cell(2, 1).Value("Alpha");
                sheet.Cell(2, 2).Value(42);
                File.WriteAllBytes(path, document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb }));
            }
            ReplaceXlsbWorksheetLastColumn(path, 16_383);

            using DbDataReader reader = ExcelDocument.OpenReader(path);
            Assert.Equal(2, reader.FieldCount);
            Assert.True(reader.Read());
            Assert.Equal("Alpha", reader.GetString(0));
            Assert.Equal(42, reader.GetInt32(1));
        } finally {
            File.Delete(path);
        }
    }

    // Load reports a damaged workbook as invalid; the reader opens a worksheet lazily and reports the damaged part as it reads it.
    private static Exception AssertXlsbReaderRejects(
        string path,
        bool useEditableReader) {
        if (!useEditableReader) {
            return Assert.Throws<InvalidDataException>(
                () => { using var reader = ExcelDocument.OpenReader(path); _ = reader.FieldCount; });
        }
        OfficeInvalidFileException exception = Assert.Throws<OfficeInvalidFileException>(() => {
            using ExcelDocument document = ExcelDocument.Load(path);
        });
        Assert.Equal(OfficeLimitOwners.Excel, exception.Owner);
        return exception;
    }

    private static string CreateTwoSheetXlsb() {
        string path = Path.Combine(
            Path.GetTempPath(),
            $"OfficeIMO.Excel.SheetRelationships.{Guid.NewGuid():N}.xlsb");
        using ExcelDocument document = ExcelDocument.Create();
        ExcelSheet first = document.AddSheet("First");
        first.Cell(1, 1).Value("Value");
        first.Cell(2, 1).Value("Ready");
        ExcelSheet second = document.AddSheet("Second");
        second.Cell(1, 1).Value("Value");
        second.Cell(2, 1).Value("Ignored");
        File.WriteAllBytes(path, document.ToBytes(new ExcelSaveOptions { Format = ExcelFileFormat.Xlsb }));
        return path;
    }

    private static void MakeWorkbookRelationshipExternal(
        string path,
        string relationshipSuffix) {
        UpdateWorkbookRelationships(path, relationships => {
            XElement relationship = relationships
                .First(element => ((string?)element.Attribute("Type"))
                    ?.EndsWith(
                        "/" + relationshipSuffix,
                        StringComparison.Ordinal) == true);
            relationship.SetAttributeValue(
                "Target",
                $"https://example.invalid/{relationshipSuffix}.bin");
            relationship.SetAttributeValue("TargetMode", "External");
        });
    }

    private static void ChangeWorksheetRelationshipType(
        string path,
        int worksheetOccurrence,
        string relationshipSuffix) {
        UpdateWorkbookRelationships(path, relationships => {
            XElement relationship = relationships
                .Where(element => ((string?)element.Attribute("Type"))
                    ?.EndsWith("/worksheet", StringComparison.Ordinal) == true)
                .ElementAt(worksheetOccurrence);
            string currentType = (string)relationship.Attribute("Type")!;
            int separator = currentType.LastIndexOf('/');
            Assert.True(separator >= 0);
            relationship.SetAttributeValue(
                "Type",
                currentType.Substring(0, separator + 1) + relationshipSuffix);
        });
    }

    private static void UpdateWorkbookRelationships(
        string path,
        Action<IReadOnlyList<XElement>> update) {
        const string entryName = "xl/_rels/workbook.bin.rels";
        byte[] bytes = PackageEntries.ReadBytes(path, entryName);
        XDocument document;
        using (var input = new MemoryStream(bytes, writable: false)) {
            document = XDocument.Load(input);
        }

        XNamespace relationshipsNamespace =
            "http://schemas.openxmlformats.org/package/2006/relationships";
        IReadOnlyList<XElement> relationships = document
            .Descendants(relationshipsNamespace + "Relationship")
            .ToArray();
        update(relationships);

        using var output = new MemoryStream();
        document.Save(output);
        PackageEntries.Replace(path, entryName, output.ToArray());
    }

}
