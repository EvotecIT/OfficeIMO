using System.IO.Compression;
using System.Xml.Linq;
using DocumentFormat.OpenXml.CustomProperties;
using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests {
    /// <summary>
    /// Tests related to custom document properties.
    /// </summary>
    public partial class Word {
        /// <summary>
        /// Creates a document with custom properties and verifies values.
        /// </summary>
        [Fact]
        public void CustomPropertyInfersBinaryValuesAndSavesWithoutOpeningTheSdk() {
            using WordDocument document = WordDocument.Create();
            byte[] value = { 0x00, 0x80, 0xff };
            document.CustomProperties.Set("Binary", new OfficeCustomProperty(value));
            using var package = new MemoryStream(document.ToBytes());
#if NET
#endif

            using WordDocument reopened = WordDocument.Load(package);
            Assert.Equal(value, reopened.CustomProperties["Binary"].Binary);
#if NET
#endif
        }

        [Fact]
        public void UnsignedAndDecimalNumberPropertiesSaveAndReloadExactly() {
            using WordDocument document = WordDocument.Create();
            document.CustomProperties.Set("UInt", OfficeCustomProperty.FromValue(uint.MaxValue));
            document.CustomProperties.Set("ULong", OfficeCustomProperty.FromValue(ulong.MaxValue));
            document.CustomProperties.Set("Exact", OfficeCustomProperty.FromValue(9007199254740993m));
            using var package = new MemoryStream(document.ToBytes());

            using WordDocument reopened = WordDocument.Load(package);
            Assert.Equal(uint.MaxValue, reopened.CustomProperties["UInt"].NumberInteger);
            Assert.Equal(ulong.MaxValue, reopened.CustomProperties["ULong"].Value);
            Assert.Equal(9007199254740993m, reopened.CustomProperties["Exact"].Value);
        }

        [Fact]
        public void CustomPropertyReplacementKeepsItsForeignChildren() {
            XNamespace variant = "http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes";
            XNamespace extension = "urn:officeimo:custom-property";
            using var package = new MemoryStream();
            using (WordDocument document = WordDocument.Create()) {
                document.CustomProperties.Set("Owner", new OfficeCustomProperty("Before"));
                document.Save(package);
            }
            using (var archive = new ZipArchive(package, ZipArchiveMode.Update, leaveOpen: true)) {
                ZipArchiveEntry entry = archive.GetEntry("docProps/custom.xml")!;
                XElement root;
                using (Stream input = entry.Open()) root = XElement.Load(input);
                XElement owner = root.Elements().Single();
                owner.Add(new XElement(extension + "annotation", "Keep"));
                root.Add(new XElement(owner.Name, new XAttribute("name", "Vector"),
                    new XAttribute("fmtid", owner.Attribute("fmtid")!.Value), new XAttribute("pid", 3),
                    new XElement(variant + "vector", new XAttribute("baseType", "lpwstr"), new XAttribute("size", 1),
                        new XElement(variant + "lpwstr", "Entry"))));
                entry.Delete();
                using Stream output = archive.CreateEntry("docProps/custom.xml").Open();
                root.Save(output);
            }

            package.Position = 0;
            using WordDocument opened = WordDocument.Load(package);
            opened.CustomProperties.Set("Owner", new OfficeCustomProperty("After"));
            OfficeCustomProperty vector = opened.CustomProperties["Vector"];
            Assert.Null(vector.Text);
            Assert.Equal("Entry", XElement.Parse(Assert.IsType<string>(vector.Value)).Value);
            using var saved = new ZipArchive(new MemoryStream(opened.ToBytes()), ZipArchiveMode.Read);
            using Stream savedPart = saved.GetEntry("docProps/custom.xml")!.Open();
            XElement properties = XElement.Load(savedPart);
            XElement property = properties.Elements().Single(element => (string?)element.Attribute("name") == "Owner");
            Assert.Equal("After", property.Element(variant + "lpwstr")?.Value);
            Assert.Equal("Keep", property.Element(extension + "annotation")?.Value);
            Assert.Equal("Entry", properties.Descendants(variant + "vector").Single().Value);
        }

        [Fact]
        public void Test_SimpleWordDocumentCreationWithCustomProperties() {
            string filePath = Path.Combine(_directoryWithFiles, "SimpleWordDocumentCreationWithProperties.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {

                document.Properties.Author = "Przemysław Kłys";
                document.Properties.Title = "Test document";

                document.Properties.Description = "Test document used during testing";
                document.Properties.Category = "Some Category";
                document.Properties.Subject = "Some Subject";
                document.Properties.LastModifiedBy = "Zenon Jaskuła";
                document.Properties.Keywords = "Keyword1,Keyword2";

                document.Properties.Created = new DateTime(2000, 05, 01);
                document.Properties.Modified = new DateTime(2000, 06, 01);
                document.Properties.LastPrinted = new DateTime(2000, 07, 01);
                document.Properties.Version = "0.1.0";
                document.Properties.Revision = "0.5.0";

                document.CustomProperties.Set("TestProperty", new OfficeCustomProperty(new DateTime(2000,1,1, 5, 5, 5)));
                document.CustomProperties.Set("MyName", new OfficeCustomProperty("Some text"));
                document.CustomProperties.Set("IsTodayGreatDay", new OfficeCustomProperty(true));
                document.CustomProperties.Set("Number", new OfficeCustomProperty(1500));
                document.CustomProperties.Set("NumberDouble", new OfficeCustomProperty(15.00));

                document.CustomProperties.Set("TestDifferentWay", new OfficeCustomProperty("String", OfficeCustomPropertyType.Text));
                document.CustomProperties.Set("TestDifferentWayNumber", new OfficeCustomProperty(15, OfficeCustomPropertyType.NumberInteger));

                Assert.True(document.Properties.Author == "Przemysław Kłys", "Wrong creator");
                Assert.True(document.Properties.Title == "Test document", "Wrong Title");
                Assert.True(document.Properties.Description == "Test document used during testing", "Wrong Description");
                Assert.True(document.Properties.Category == "Some Category", "Wrong Category");
                Assert.True(document.Properties.Subject == "Some Subject", "Wrong Subject");
                Assert.True(document.Properties.LastModifiedBy == "Zenon Jaskuła", "Wrong LastModifiedBy");
                Assert.True(document.Properties.Keywords == "Keyword1,Keyword2", "Wrong Keywords");
                Assert.True(document.Properties.Created == new DateTime(2000, 05, 01), "Wrong Created");
                Assert.True(document.Properties.Modified == new DateTime(2000, 06, 01), "Wrong Modified");
                Assert.True(document.Properties.LastPrinted == new DateTime(2000, 07, 01), "Wrong LastPrinted");
                Assert.True(document.Properties.Version == "0.1.0", "Wrong Version");
                Assert.True(document.Properties.Revision == "0.5.0", "Wrong Revision");

                // check custom properties
                Assert.True((DateTime) document.CustomProperties["TestProperty"].Value == new DateTime(2000, 1, 1, 5, 5, 5));
                Assert.True(document.CustomProperties["TestProperty"].Date == new DateTime(2000, 1, 1, 5, 5, 5));
                Assert.True(((string)document.CustomProperties["MyName"].Value) == "Some text");
                Assert.True(document.CustomProperties["MyName"].Text == "Some text");
                Assert.True((bool) document.CustomProperties["IsTodayGreatDay"].Value == true);
                Assert.True(document.CustomProperties["IsTodayGreatDay"].Bool == true);

                Assert.True(document.CustomProperties["Number"].NumberInteger == 1500);
                Assert.True((int) document.CustomProperties["Number"].Value == 1500);

                Assert.True(document.CustomProperties["NumberDouble"].NumberDouble == 15.00);
                Assert.True((double)document.CustomProperties["NumberDouble"].Value == 15.00);
                
                Assert.True(((string)document.CustomProperties["TestDifferentWay"].Value) == "String");
                Assert.True(document.CustomProperties["TestDifferentWay"].Text == "String");
                Assert.True(document.CustomProperties["TestDifferentWayNumber"].NumberInteger == 15);
                Assert.True((int)document.CustomProperties["TestDifferentWayNumber"].Value == 15);

                document.Save();
            }
            using (WordDocument document = WordDocument.Load(Path.Combine(_directoryWithFiles, "SimpleWordDocumentCreationWithProperties.docx"))) {

                Assert.True(document.Properties.Author == "Przemysław Kłys", "Wrong creator");
                Assert.True(document.Properties.Title == "Test document", "Wrong Title");
                Assert.True(document.Properties.Description == "Test document used during testing", "Wrong Description");
                Assert.True(document.Properties.Category == "Some Category", "Wrong Category");
                Assert.True(document.Properties.Subject == "Some Subject", "Wrong Subject");
                Assert.True(document.Properties.LastModifiedBy == "Zenon Jaskuła", "Wrong LastModifiedBy");
                Assert.True(document.Properties.Keywords == "Keyword1,Keyword2", "Wrong Keywords");
                Assert.True(document.Properties.Created == new DateTime(2000, 05, 01), "Wrong Created");
                Assert.True(document.Properties.Modified == new DateTime(2000, 06, 01), "Wrong Modified");
                Assert.True(document.Properties.LastPrinted == new DateTime(2000, 07, 01), "Wrong LastPrinted");
                Assert.True(document.Properties.Version == "0.1.0", "Wrong Version");
                Assert.True(document.Properties.Revision == "0.5.0", "Wrong Revision");
                document.Properties.Modified = new DateTime(2001, 06, 01);
                document.Properties.Author = "Evotec Services";

                // check custom properties
                Assert.True((DateTime)document.CustomProperties["TestProperty"].Value == new DateTime(2000, 1, 1, 5, 5, 5));
                Assert.True(document.CustomProperties["TestProperty"].Date == new DateTime(2000, 1, 1,5,5,5));
                Assert.True(((string) document.CustomProperties["MyName"].Value) == "Some text");
                Assert.True(document.CustomProperties["MyName"].Text == "Some text");
                Assert.True((bool)document.CustomProperties["IsTodayGreatDay"].Value == true);
                Assert.True(document.CustomProperties["IsTodayGreatDay"].Bool == true);

                Assert.True(document.CustomProperties["Number"].NumberInteger == 1500);
                Assert.True((int)document.CustomProperties["Number"].Value == 1500);

                Assert.True(document.CustomProperties["NumberDouble"].NumberDouble == 15.00);
                Assert.True((double)document.CustomProperties["NumberDouble"].Value == 15.00);

                Assert.True(((string)document.CustomProperties["TestDifferentWay"].Value) == "String");
                Assert.True(document.CustomProperties["TestDifferentWay"].Text == "String");
                Assert.True(document.CustomProperties["TestDifferentWayNumber"].NumberInteger == 15);
                Assert.True((int)document.CustomProperties["TestDifferentWayNumber"].Value == 15);

                document.CustomProperties.Set("NumberDouble", new OfficeCustomProperty(6.15));
                document.CustomProperties.Set("TestProperty", new OfficeCustomProperty(new DateTime(2010, 1, 1, 5, 5, 5)));

                document.Save();
            }
            using (WordDocument document = WordDocument.Load(Path.Combine(_directoryWithFiles, "SimpleWordDocumentCreationWithProperties.docx"))) {

                Assert.True(document.Properties.Author == "Evotec Services", "Wrong creator");
                Assert.True(document.Properties.Title == "Test document", "Wrong Title");
                Assert.True(document.Properties.Description == "Test document used during testing", "Wrong Description");
                Assert.True(document.Properties.Category == "Some Category", "Wrong Category");
                Assert.True(document.Properties.Subject == "Some Subject", "Wrong Subject");
                Assert.True(document.Properties.LastModifiedBy == "Zenon Jaskuła", "Wrong LastModifiedBy");
                Assert.True(document.Properties.Keywords == "Keyword1,Keyword2", "Wrong Keywords");
                Assert.True(document.Properties.Created == new DateTime(2000, 05, 01), "Wrong Created");
                Assert.True(document.Properties.Modified == new DateTime(2001, 06, 01), "Wrong Modified");
                Assert.True(document.Properties.LastPrinted == new DateTime(2000, 07, 01), "Wrong LastPrinted");
                Assert.True(document.Properties.Version == "0.1.0", "Wrong Version");
                Assert.True(document.Properties.Revision == "0.5.0", "Wrong Revision");


                // check custom properties
                Assert.True((DateTime)document.CustomProperties["TestProperty"].Value == new DateTime(2010, 1, 1, 5, 5, 5));
                Assert.True(document.CustomProperties["TestProperty"].Date == new DateTime(2010, 1, 1, 5, 5, 5));
                Assert.True(((string)document.CustomProperties["MyName"].Value) == "Some text");
                Assert.True(document.CustomProperties["MyName"].Text == "Some text");
                Assert.True((bool)document.CustomProperties["IsTodayGreatDay"].Value == true);
                Assert.True(document.CustomProperties["IsTodayGreatDay"].Bool == true);

                Assert.True(document.CustomProperties["Number"].NumberInteger == 1500);
                Assert.True((int)document.CustomProperties["Number"].Value == 1500);

                Assert.True(document.CustomProperties["NumberDouble"].NumberDouble == 6.15);
                Assert.True((double)document.CustomProperties["NumberDouble"].Value == 6.15);

                Assert.True(((string)document.CustomProperties["TestDifferentWay"].Value) == "String");
                Assert.True(document.CustomProperties["TestDifferentWay"].Text == "String");
                Assert.True(document.CustomProperties["TestDifferentWayNumber"].NumberInteger == 15);
                Assert.True((int)document.CustomProperties["TestDifferentWayNumber"].Value == 15);

                document.Save();
            }
        }

        [Fact]
        public void Test_WordCustomDocumentProperties_RoundTripBinaryValue() {
            string filePath = Path.Combine(_directoryWithFiles, "WordCustomDocumentProperties.Binary.docx");
            byte[] payload = { 0x00, 0x01, 0x42, 0x80, 0xff };

            using (WordDocument document = WordDocument.Create(filePath)) {
                document.AddParagraph("Binary custom property");
                document.CustomProperties.Set("BinaryPayload", new OfficeCustomProperty(payload));
                document.Save();
            }

            using (WordprocessingDocument package = WordprocessingDocument.Open(filePath, false)) {
                CustomDocumentProperty binary = package.CustomFilePropertiesPart!.Properties!.Elements<CustomDocumentProperty>().First(property => property.Name == "BinaryPayload");
                Assert.NotNull(binary.VTBlob);
                Assert.Equal(Convert.ToBase64String(payload), binary.VTBlob!.Text);
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                OfficeCustomProperty property = document.CustomProperties["BinaryPayload"];
                Assert.Equal(OfficeCustomPropertyType.Binary, property.PropertyType);
                Assert.Equal(payload, property.Binary);
            }
        }
    }
}
