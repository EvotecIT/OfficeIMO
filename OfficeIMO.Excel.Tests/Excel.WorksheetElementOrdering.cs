using System.IO.Compression;
using System.Xml.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        private static readonly XNamespace OrderingSheet = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        private static readonly XNamespace OrderingCompatibility = "http://schemas.openxmlformats.org/markup-compatibility/2006";
        private static readonly XNamespace OrderingVendor = "urn:officeimo:test:worksheet-ordering";
        private static readonly XNamespace OrderingRelationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void Test_WorksheetOrdering_SavesHyperlinksBeforeMarginsAcrossIgnorableMarkup(bool alternateContent) {
            using MemoryStream input = CreateWorksheetOrderingPackage();
            EditWorksheetOrderingMarkup(input, worksheet => {
                worksheet.SetAttributeValue(XNamespace.Xmlns + "vendor", OrderingVendor.NamespaceName);
                worksheet.SetAttributeValue(OrderingCompatibility + "Ignorable", "vendor");
                worksheet.Add(OrderingPageMargins());
                worksheet.Add(alternateContent
                    ? new XElement(OrderingCompatibility + "AlternateContent",
                        new XElement(OrderingCompatibility + "Choice", new XAttribute("Requires", "vendor"),
                            new XElement(OrderingVendor + "payload", "keep")),
                        new XElement(OrderingCompatibility + "Fallback", new XElement(OrderingSheet + "headerFooter")))
                    : new XElement(OrderingVendor + "payload", "keep"));
                worksheet.Add(OrderingExtension());
            });

            AssertWorksheetOrderingPackageValid(input.ToArray());
            using var workbook = ExcelDocument.Load(input);
            workbook.Sheets[0].SetHyperlink(1, 1, "https://example.org/", style: false);
            byte[] saved = workbook.ToBytes();
            XElement raw = ReadWorksheetOrderingMarkup(saved);
            AssertWorksheetOrdering(raw, OrderingSheet + "hyperlinks", OrderingSheet + "pageMargins");
            Assert.Equal("keep", (string?)raw.Descendants(OrderingVendor + "payload").Single());
            AssertWorksheetOrderingExtension(raw);
            AssertWorksheetOrderingPackageValid(saved);
        }

        [Fact]
        public void Test_WorksheetOrdering_ProtectsBeforeFallbackPageMargins() {
            using MemoryStream input = CreateWorksheetOrderingPackage();
            EditWorksheetOrderingMarkup(input, worksheet => {
                worksheet.Add(new XElement(OrderingCompatibility + "AlternateContent",
                    new XAttribute(XNamespace.Xmlns + "unknown", OrderingVendor.NamespaceName),
                    new XElement(OrderingCompatibility + "Choice", new XAttribute("Requires", "unknown"),
                        new XElement(OrderingSheet + "sheetCalcPr", new XAttribute("fullCalcOnLoad", "1"))),
                    new XElement(OrderingCompatibility + "Fallback", OrderingPageMargins())));
                worksheet.Add(OrderingExtension());
            });

            AssertWorksheetOrderingPackageValid(input.ToArray());
            using var workbook = ExcelDocument.Load(input);
            workbook.Sheets[0].Protect();
            byte[] saved = workbook.ToBytes();
            XElement raw = ReadWorksheetOrderingMarkup(saved);
            AssertWorksheetOrdering(raw, OrderingSheet + "sheetProtection", OrderingCompatibility + "AlternateContent");
            Assert.Equal("1", (string?)raw.Descendants(OrderingSheet + "sheetCalcPr").Single().Attribute("fullCalcOnLoad"));
            Assert.Equal("0.7", (string?)raw.Descendants(OrderingSheet + "pageMargins").Single().Attribute("left"));
            AssertWorksheetOrderingExtension(raw);
            AssertWorksheetOrderingPackageValid(saved);
        }

        [Fact]
        public void Test_WorksheetOrdering_RoundTripsFormControlAndTable() {
            const string spreadsheet2010 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
            XNamespace vml = "urn:schemas-microsoft-com:vml";
            XNamespace client = "urn:schemas-microsoft-com:office:excel";
            using MemoryStream input = CreateWorksheetOrderingPackage(withTable: true);
            string drawingId;
            string controlId;
            using (var package = SpreadsheetDocument.Open(input, true)) {
                WorksheetPart worksheet = package.WorkbookPart!.WorksheetParts.Single();
                // A worksheet note and the form button share the worksheet's VML part.
                VmlDrawingPart drawing = worksheet.VmlDrawingParts.Single();
                XElement drawingMarkup;
                using (Stream markup = drawing.GetStream(FileMode.Open, FileAccess.Read)) drawingMarkup = XElement.Load(markup);
                drawingMarkup.Add(new XElement(vml + "shape", new XAttribute("id", "_x0000_s1026"),
                    new XAttribute("style", "position:absolute;width:72pt;height:20pt"),
                    new XElement(client + "ClientData", new XAttribute("ObjectType", "Button"),
                        new XElement(client + "Row", "4"), new XElement(client + "Column", "3"))));
                using (Stream markup = drawing.GetStream(FileMode.Create, FileAccess.Write)) drawingMarkup.Save(markup);
                var control = worksheet.AddNewPart<ControlPropertiesPart>();
                using (var writer = new StreamWriter(control.GetStream(FileMode.Create))) {
                    writer.Write($"<formControlPr xmlns=\"{spreadsheet2010}\" objectType=\"Button\" />");
                }
                drawingId = worksheet.GetIdOfPart(drawing);
                controlId = worksheet.GetIdOfPart(control);
            }
            EditWorksheetOrderingMarkup(input, worksheet => {
                // Excel declares this alias on an ancestor of the Choice.
                worksheet.SetAttributeValue(XNamespace.Xmlns + "controlFeatures", spreadsheet2010);
                XElement tableParts = worksheet.Element(OrderingSheet + "tableParts")!;
                XElement legacyDrawing = worksheet.Element(OrderingSheet + "legacyDrawing")!;
                legacyDrawing.Remove();
                tableParts.AddBeforeSelf(OrderingPageMargins(), legacyDrawing,
                    new XElement(OrderingCompatibility + "AlternateContent",
                        new XElement(OrderingCompatibility + "Choice", new XAttribute("Requires", "controlFeatures"),
                            new XElement(OrderingSheet + "controls", new XElement(OrderingSheet + "control",
                                new XAttribute("shapeId", "1026"), new XAttribute("name", "Approve"),
                                new XAttribute(OrderingRelationships + "id", controlId)))),
                        new XElement(OrderingCompatibility + "Fallback")));
                worksheet.Add(OrderingExtension());
            });

            AssertWorksheetOrderingPackageValid(input.ToArray());
            using var workbook = ExcelDocument.Load(input);
            ExcelSheet sheet = workbook.Sheets[0];
            sheet.SetHyperlink(4, 4, "https://example.org/", style: false);
            sheet.Protect();
            byte[] saved = workbook.ToBytes();
            XElement raw = ReadWorksheetOrderingMarkup(saved);
            AssertWorksheetOrdering(raw, OrderingSheet + "sheetProtection", OrderingSheet + "mergeCells",
                OrderingSheet + "conditionalFormatting", OrderingSheet + "hyperlinks", OrderingSheet + "pageMargins",
                OrderingSheet + "legacyDrawing", OrderingCompatibility + "AlternateContent", OrderingSheet + "tableParts");
            XElement choice = raw.Descendants(OrderingCompatibility + "Choice").Single();
            Assert.Equal(spreadsheet2010, choice.GetNamespaceOfPrefix((string)choice.Attribute("Requires")!)!.NamespaceName);
            Assert.Equal(controlId, (string?)choice.Descendants(OrderingSheet + "control").Single().Attribute(OrderingRelationships + "id"));
            AssertWorksheetOrderingExtension(raw);
            using (var reopened = SpreadsheetDocument.Open(new MemoryStream(saved), false)) {
                WorksheetPart worksheet = reopened.WorkbookPart!.WorksheetParts.Single();
                Assert.IsType<ControlPropertiesPart>(worksheet.GetPartById(controlId));
                var drawing = Assert.IsType<VmlDrawingPart>(worksheet.GetPartById(drawingId));
                using Stream markup = drawing.GetStream(FileMode.Open, FileAccess.Read);
                Assert.Contains(XElement.Load(markup).Elements(vml + "shape"), shape => (string?)shape.Attribute("id") == "_x0000_s1026");
                Assert.Single(worksheet.TableDefinitionParts);
            }
            AssertWorksheetOrderingPackageValid(saved);
        }

        private static MemoryStream CreateWorksheetOrderingPackage(bool withTable = false) {
            using var seed = ExcelDocument.Create();
            ExcelSheet sheet = seed.AddSheet("Data");
            sheet.Cell(1, 1).SetValue("Key");
            if (withTable) {
                sheet.Cell(1, 2).SetValue("Amount");
                sheet.Cell(2, 1).SetValue("A");
                sheet.Cell(2, 2).SetValue(1);
                sheet.AddTable("A1:B2", name: "SampleTable");
                sheet.Range("D1:E1").Merge();
                sheet.SetComment("C3", "Worksheet note");
            }
            byte[] bytes = seed.ToBytes();
            var input = new MemoryStream();
            input.Write(bytes, 0, bytes.Length);
            input.Position = 0;
            if (withTable) {
                EditWorksheetOrderingMarkup(input, worksheet => {
                    worksheet.Element(OrderingSheet + "tableParts")!.AddBeforeSelf(
                        new XElement(OrderingSheet + "conditionalFormatting", new XAttribute("sqref", "B2"),
                            new XElement(OrderingSheet + "cfRule",
                                new XAttribute("type", "expression"), new XAttribute("priority", "1"),
                                new XElement(OrderingSheet + "formula", "B2>0"))));
                });
            }
            return input;
        }

        private static XElement OrderingPageMargins() => new(OrderingSheet + "pageMargins",
            new XAttribute("left", "0.7"), new XAttribute("right", "0.7"), new XAttribute("top", "0.75"),
            new XAttribute("bottom", "0.75"), new XAttribute("header", "0.3"), new XAttribute("footer", "0.3"));

        private static XElement OrderingExtension() => new(OrderingSheet + "extLst",
            new XElement(OrderingSheet + "ext", new XAttribute("uri", OrderingVendor.NamespaceName),
                new XElement(OrderingVendor + "extension", "retain")));

        private static void EditWorksheetOrderingMarkup(MemoryStream input, Action<XElement> edit) {
            input.Position = 0;
            using (var archive = new ZipArchive(input, ZipArchiveMode.Update, leaveOpen: true)) {
                const string path = "xl/worksheets/sheet1.xml";
                ZipArchiveEntry entry = archive.GetEntry(path)!;
                XElement root;
                using (Stream stream = entry.Open()) root = XElement.Load(stream);
                edit(root);
                entry.Delete();
                using Stream output = archive.CreateEntry(path).Open();
                root.Save(output);
            }
            input.Position = 0;
        }

        private static XElement ReadWorksheetOrderingMarkup(byte[] package) {
            using var archive = new ZipArchive(new MemoryStream(package));
            using Stream stream = archive.GetEntry("xl/worksheets/sheet1.xml")!.Open();
            return XElement.Load(stream);
        }

        private static void AssertWorksheetOrdering(XElement root, params XName[] names) =>
            Assert.Equal(names, root.Elements().Select(element => element.Name).Where(names.Contains).ToArray());

        private static void AssertWorksheetOrderingExtension(XElement root) {
            XElement extension = root.Elements().Last();
            Assert.Equal(OrderingSheet + "extLst", extension.Name);
            Assert.Equal("retain", (string?)extension.Descendants(OrderingVendor + "extension").Single());
        }

        private static void AssertWorksheetOrderingPackageValid(byte[] saved) {
            var settings = new OpenSettings {
                MarkupCompatibilityProcessSettings = new MarkupCompatibilityProcessSettings(
                    MarkupCompatibilityProcessMode.ProcessAllParts, FileFormatVersions.Office2010)
            };
            using var package = SpreadsheetDocument.Open(new MemoryStream(saved), false, settings);
            Assert.Empty(new OpenXmlValidator(FileFormatVersions.Office2010).Validate(package));
        }
    }
}
