using System.Data;
using DocumentFormat.OpenXml.CustomProperties;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.VariantTypes;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void Test_ExcelCustomDocumentProperties_RoundTripTypedValues() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelCustomDocumentProperties.xlsx");
            DateTime reviewedAt = new DateTime(2026, 6, 22, 8, 30, 0, DateTimeKind.Utc);

            using (var document = ExcelDocument.Create(filePath)) {
                document.CustomProperties.Set("ReleaseStatus", new OfficeCustomProperty("Approved"));
                document.CustomProperties.Set("Ticket", new OfficeCustomProperty(42));
                document.CustomProperties.Set("Score", new OfficeCustomProperty(98.5D));
                document.CustomProperties.Set("Reviewed", new OfficeCustomProperty(true));
                document.CustomProperties.Set("ReviewedAt", OfficeCustomProperty.FromValue(reviewedAt));
                document.AddSheet("Data").Cell(1, 1).Value("Ready");
                document.Save();
            }

            using (var document = ExcelDocument.Load(filePath)) {
                Assert.Equal("Approved", document.CustomProperties["ReleaseStatus"].Text);
                Assert.Equal(42, document.CustomProperties["Ticket"].NumberInteger);
                Assert.Equal(98.5D, document.CustomProperties["Score"].NumberDouble);
                Assert.True(document.CustomProperties["Reviewed"].Bool);
                Assert.Equal(reviewedAt, document.CustomProperties["ReviewedAt"].Date);

                document.CustomProperties.Set("ReleaseStatus", new OfficeCustomProperty("Published"));
                Assert.True(document.CustomProperties.Remove("Ticket"));
                document.Save();
            }

            using (var document = ExcelDocument.Load(filePath)) {
                Assert.Equal("Published", document.CustomProperties["ReleaseStatus"].Text);
                Assert.False(document.CustomProperties.ContainsKey("Ticket"));
            }
        }

        [Fact]
        public void Test_ExcelCustomDocumentProperties_PreserveNumericCompatibilityTypes() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelCustomDocumentProperties.NumericCompatibility.xlsx");
            long largeTicket = (long)int.MaxValue + 42L;
            ulong unsignedTicket = ulong.MaxValue;

            using (var document = ExcelDocument.Create(filePath)) {
                document.CustomProperties.Set("LargeTicket", OfficeCustomProperty.FromValue(largeTicket));
                document.CustomProperties.Set("UnsignedTicket", OfficeCustomProperty.FromValue(unsignedTicket));
                document.CustomProperties.Set("Score", new OfficeCustomProperty(12345.6789012345D));
                document.CustomProperties.Set("Reviewed", new OfficeCustomProperty(true));
                document.AddSheet("Data").Cell(1, 1).Value("Ready");
                document.Save();
            }

            using (SpreadsheetDocument package = SpreadsheetDocument.Open(filePath, true)) {
                CustomFilePropertiesPart customPart = package.CustomFilePropertiesPart!;
                CustomDocumentProperty reviewed = customPart.Properties!.Elements<CustomDocumentProperty>().First(property => property.Name == "Reviewed");
                reviewed.VTBool = new VTBool("1");
                customPart.Properties.Save();
            }

            using (var document = ExcelDocument.Load(filePath)) {
                Assert.Equal(largeTicket, document.CustomProperties["LargeTicket"].Value);
                Assert.Equal(unsignedTicket, document.CustomProperties["UnsignedTicket"].Value);
                Assert.True(document.CustomProperties["Reviewed"].Bool);
                document.Save();
            }

            using (SpreadsheetDocument package = SpreadsheetDocument.Open(filePath, false)) {
                CustomFilePropertiesPart customPart = package.CustomFilePropertiesPart!;
                CustomDocumentProperty large = customPart.Properties!.Elements<CustomDocumentProperty>().First(property => property.Name == "LargeTicket");
                CustomDocumentProperty unsigned = customPart.Properties!.Elements<CustomDocumentProperty>().First(property => property.Name == "UnsignedTicket");
                CustomDocumentProperty score = customPart.Properties!.Elements<CustomDocumentProperty>().First(property => property.Name == "Score");
                Assert.NotNull(large.VTInt64);
                Assert.Equal(largeTicket.ToString(System.Globalization.CultureInfo.InvariantCulture), large.VTInt64!.Text);
                Assert.NotNull(unsigned.VTUnsignedInt64);
                Assert.Equal(unsignedTicket.ToString(System.Globalization.CultureInfo.InvariantCulture), unsigned.VTUnsignedInt64!.Text);
                Assert.NotNull(score.VTDouble);
            }
        }

        [Fact]
        public void Test_ExcelCustomDocumentProperties_RoundTripBinaryValue() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelCustomDocumentProperties.Binary.xlsx");
            byte[] payload = { 0x00, 0x01, 0x42, 0x80, 0xff };

            using (var document = ExcelDocument.Create(filePath)) {
                document.CustomProperties.Set("BinaryPayload", OfficeCustomProperty.FromValue(payload));
                document.AddSheet("Data").Cell(1, 1).Value("Binary");
                document.Save();
            }

            using (SpreadsheetDocument package = SpreadsheetDocument.Open(filePath, false)) {
                CustomFilePropertiesPart customPart = package.CustomFilePropertiesPart!;
                CustomDocumentProperty binary = customPart.Properties!.Elements<CustomDocumentProperty>().First(property => property.Name == "BinaryPayload");
                Assert.NotNull(binary.VTBlob);
                Assert.Equal(Convert.ToBase64String(payload), binary.VTBlob!.Text);
            }

            using (var document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                OfficeCustomProperty property = document.CustomProperties["BinaryPayload"];
                Assert.Equal(OfficeCustomPropertyType.Binary, property.PropertyType);
                Assert.Equal(payload, property.Binary);
            }

            using var output = new MemoryStream();
            using (var document = ExcelDocument.Load(filePath)) {
                byte[] changed = document.CustomProperties["BinaryPayload"].Binary!;
                changed[0] = 17;
                document.CustomProperties.Set("BinaryPayload", new OfficeCustomProperty(changed));
                string copyPath = Path.Combine(_directoryWithFiles, "ExcelCustomDocumentProperties.BinaryCopy.xlsx");
                document.SaveCopy(copyPath);
                using (var copy = ExcelDocument.Load(copyPath))
                    Assert.Equal(17, copy.CustomProperties["BinaryPayload"].Binary![0]);
                document["Data"].Cell(1, 1).Value("Changed cell");
                document.Save(output);
                Assert.True(document.IsPackageDeferred);
            }
            using (var package = SpreadsheetDocument.Open(new MemoryStream(output.ToArray()), false)) {
                var binary = package.CustomFilePropertiesPart!.Properties!.Elements<CustomDocumentProperty>()
                    .Single(property => property.Name == "BinaryPayload");
                Assert.Equal(17, Convert.FromBase64String(binary.VTBlob!.Text)[0]);
            }
        }

        [Fact]
        public void Test_ExcelCustomDocumentProperties_DisqualifyDirectDataSetFastSave() {
            string filePath = Path.Combine(_directoryWithFiles, "ExcelCustomDocumentProperties.DirectDataSet.xlsx");
            var data = new DataTable("Data");
            data.Columns.Add("Name", typeof(string));
            data.Rows.Add("Alpha");

            using (var document = ExcelDocument.Create(filePath)) {
                var dataSet = new DataSet();
                dataSet.Tables.Add(data);
                document.InsertDataSet(dataSet);
                document.CustomProperties.Set("Workflow", new OfficeCustomProperty("Reviewed"));
                document.Save();
            }

            using (var document = ExcelDocument.Load(filePath, new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.OfficeDocumentAccessMode.ReadOnly })) {
                Assert.Equal("Reviewed", document.CustomProperties["Workflow"].Text);
            }
        }

        [Fact]
        public void Test_ExcelCustomDocumentProperties_DirectDictionaryAccessValidatesKeys() {
            using var document = ExcelDocument.Create(new MemoryStream());

            Assert.Throws<ArgumentException>(() => document.CustomProperties.Set(" ", new OfficeCustomProperty("Invalid")));
            Assert.Throws<ArgumentException>(() => document.CustomProperties.Set("\t", new OfficeCustomProperty("Invalid")));

            document.CustomProperties.Set(" Workflow ", new OfficeCustomProperty("Ready"));

            Assert.True(document.CustomProperties.ContainsKey("Workflow"));
            Assert.True(document.CustomProperties.ContainsKey(" Workflow "));
            Assert.Equal("Ready", document.CustomProperties["Workflow"].Text);
        }
    }
}
