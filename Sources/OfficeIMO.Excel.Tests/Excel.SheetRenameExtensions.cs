using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using OfficeFormula = DocumentFormat.OpenXml.Office.Excel.Formula;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Theory]
        [InlineData(OfficeChartType.ColumnClustered, "barChart", "filteredBarSeries", ExcelFileFormat.Xlsx)]
        [InlineData(OfficeChartType.Pie, "pieChart", "filteredPieSeries", ExcelFileFormat.Xlsx)]
        [InlineData(OfficeChartType.ColumnClustered, "barChart", "filteredBarSeries", ExcelFileFormat.Xlsb)]
        public void RenameWorksheetPersistsFilteredChartSeriesAndPreservesUnknownExtensions(
            OfficeChartType chartType, string chartName, string filteredName, ExcelFileFormat format) {
            var (source, original) = CreateFilteredChartFixture(chartType, chartName, filteredName);
            var options = new ExcelSaveOptions { Format = format };
            if (format == ExcelFileFormat.Xlsb) {
                using var xlsx = ExcelDocument.Load(new MemoryStream(source));
                source = xlsx.ToBytes(options);
            }

            using var document = ExcelDocument.Load(new MemoryStream(source));
            document["Data"].Name = "Renamed Data";
            byte[] saved = document.ToBytes(options);
            using var reopened = ExcelDocument.Load(new MemoryStream(saved));
            Assert.Equal(12D, reopened["Renamed Data"].Cell(2, 2).GetValue<double>());
            var (_, savedChart) = ReadFilteredChartFixture(saved);
            var extensions = Assert.Single(savedChart.Descendants(ClassicChartNamespace + chartName)).Element(ClassicChartNamespace + "extLst")!.Elements(ClassicChartNamespace + "ext").ToArray();
            XElement recognized = extensions.Single(e => (string?)e.Attribute("uri") == ChartFilterExtensionUri);
            XElement opaque = extensions.Single(e => (string?)e.Attribute("uri") == OpaqueChartFilterExtensionUri);
            Assert.Equal(original.Select(formula => formula.Replace("'Data'!", "'Renamed Data'!")),
                recognized.Descendants(ClassicChartNamespace + "f").Select(formula => formula.Value));
            Assert.Equal(original, opaque.Descendants(ClassicChartNamespace + "f").Select(formula => formula.Value));
            foreach (string kind in ChartReferenceKinds) {
                Assert.Equal("'Renamed Data'!$B$2:$B$3", Assert.Single(recognized.Descendants(Chart2013Namespace + kind)).Element(Chart2013Namespace + "sqref")!.Value);
                Assert.Equal("Data!$B$2:$B$3", Assert.Single(opaque.Descendants(Chart2013Namespace + kind)).Element(Chart2013Namespace + "sqref")!.Value);
            }
            Assert.Equal("'Renamed Data'!$A$1", Assert.Single(
                Assert.Single(savedChart.Descendants(Chart2013Namespace + "filteredCategoryTitle")).Descendants(ClassicChartNamespace + "f")).Value);
        }

        private const string ChartFilterExtensionUri = "{02D57815-91ED-43CB-92C2-25804820EDAC}";
        private const string OpaqueChartFilterExtensionUri = "urn:officeimo:opaque-filter";
        private static readonly XNamespace ClassicChartNamespace = "http://schemas.openxmlformats.org/drawingml/2006/chart";
        private static readonly XNamespace Chart2013Namespace = "http://schemas.microsoft.com/office/drawing/2012/chart";
        private static readonly string[] ChartReferenceKinds = { "fullRef", "levelRef", "formulaRef" };

        [Theory]
        [InlineData(OfficeChartType.ColumnClustered, "barChart", "filteredBarSeries")]
        [InlineData(OfficeChartType.Pie, "pieChart", "filteredPieSeries")]
        public void InsertRowsPersistsFilteredChartSeriesAndPreservesUnknownExtensions(
            OfficeChartType chartType, string chartName, string filteredName) {
            var (source, _) = CreateFilteredChartFixture(chartType, chartName, filteredName);
            using var document = ExcelDocument.Load(new MemoryStream(source));
            document["Data"].InsertRows(2);

            byte[] saved = document.ToBytes();
            using var reopened = ExcelDocument.Load(new MemoryStream(saved));
            Assert.Equal(12D, reopened["Data"].Cell(3, 2).GetValue<double>());

            var (_, sourceChart) = ReadFilteredChartFixture(source);
            var (_, savedChart) = ReadFilteredChartFixture(saved);
            XElement group = Assert.Single(savedChart.Descendants(ClassicChartNamespace + chartName));
            Assert.Equal("'Data'!$B$3:$B$4", group.Element(ClassicChartNamespace + "ser")!.Element(ClassicChartNamespace + "val")!.Element(ClassicChartNamespace + "numRef")!.Element(ClassicChartNamespace + "f")!.Value);
            XElement filtered = Assert.Single(group.Descendants(Chart2013Namespace + filteredName),
                node => (string?)node.Parent!.Attribute("uri") == ChartFilterExtensionUri);
            Assert.Equal("'Data'!$B$3:$B$4", filtered.Element(Chart2013Namespace + "ser")!.Element(ClassicChartNamespace + "val")!.Element(ClassicChartNamespace + "numRef")!.Element(ClassicChartNamespace + "f")!.Value);
            foreach (string kind in ChartReferenceKinds) {
                Assert.Equal("Data!$B$3:$B$4", Assert.Single(filtered.Descendants(Chart2013Namespace + kind)).Element(Chart2013Namespace + "sqref")!.Value);
            }
            Assert.True(XNode.DeepEquals(OpaqueFilter(sourceChart), OpaqueFilter(savedChart)));
        }

        [Fact]
        public void InsertRowsRejectsOverflowInFilteredChartFullReference() {
            var (source, _) = CreateFilteredChartFixture(
                OfficeChartType.ColumnClustered, "barChart", "filteredBarSeries", "Data!$B$1048576");
            using var document = ExcelDocument.Load(new MemoryStream(source));
            Assert.Throws<InvalidOperationException>(() => document["Data"].InsertRows(2));

            byte[] saved = document.ToBytes();
            using var reopened = ExcelDocument.Load(new MemoryStream(saved));
            Assert.Equal(12D, reopened["Data"].Cell(2, 2).GetValue<double>());
            var (_, savedChart) = ReadFilteredChartFixture(saved);
            XElement filtered = Assert.Single(savedChart.Descendants(Chart2013Namespace + "filteredBarSeries"),
                node => (string?)node.Parent!.Attribute("uri") == ChartFilterExtensionUri);
            Assert.Equal("Data!$B$1048576", Assert.Single(filtered.Descendants(Chart2013Namespace + "fullRef")).Element(Chart2013Namespace + "sqref")!.Value);
        }

        private static XElement OpaqueFilter(XDocument chart) {
            var extension = new XElement(Assert.Single(chart.Descendants(ClassicChartNamespace + "ext"),
                candidate => (string?)candidate.Attribute("uri") == OpaqueChartFilterExtensionUri));
            // The SDK may spell the same namespace with a different prefix after saving the chart.
            extension.DescendantsAndSelf().Attributes().Where(attribute => attribute.IsNamespaceDeclaration).Remove();
            return extension;
        }

        private static (byte[] Source, string[] Formulas) CreateFilteredChartFixture(
            OfficeChartType chartType, string chartName, string filteredName, string fullReference = "Data!$B$2:$B$3") {
            byte[] baseline;
            using (var seed = ExcelDocument.Create()) {
                ExcelSheet data = seed.AddSheet("Data");
                data.Cell(1, 1).SetValue("Category");
                data.Cell(1, 2).SetValue("Amount");
                data.Cell(2, 1).SetValue("A");
                data.Cell(2, 2).SetValue(12);
                data.Cell(3, 1).SetValue("B");
                data.Cell(3, 2).SetValue(34);
                data.AddChart(chartType, "A1:B3", new ExcelChartOptions { Row = 4, Column = 1 });
                baseline = seed.ToBytes();
            }

            var (chartPath, chart) = ReadFilteredChartFixture(baseline);

            XElement group = Assert.Single(chart.Descendants(ClassicChartNamespace + chartName));
            XElement displayedSeries = Assert.Single(group.Elements(ClassicChartNamespace + "ser"));
            var filteredSeries = new XElement(displayedSeries) { Name = Chart2013Namespace + "ser" };
            string[] original = filteredSeries.Descendants(ClassicChartNamespace + "f").Select(formula => formula.Value).ToArray();
            Assert.Contains("'Data'!$A$2:$A$3", original);
            Assert.Contains("'Data'!$B$2:$B$3", original);
            filteredSeries.Element(ClassicChartNamespace + "val")!.Element(ClassicChartNamespace + "numRef")!.Add(new XElement(ClassicChartNamespace + "extLst",
                ChartReferenceKinds.Select(kind => new XElement(ClassicChartNamespace + "ext", new XAttribute("uri", ChartFilterExtensionUri),
                    new XElement(Chart2013Namespace + kind, new XElement(Chart2013Namespace + "sqref", kind == "fullRef" ? fullReference : "Data!$B$2:$B$3"))))));
            var filtered = new XElement(Chart2013Namespace + filteredName, filteredSeries);
            group.Add(new XElement(ClassicChartNamespace + "extLst",
                new XElement(ClassicChartNamespace + "ext", new XAttribute("uri", ChartFilterExtensionUri), filtered),
                new XElement(ClassicChartNamespace + "ext", new XAttribute("uri", OpaqueChartFilterExtensionUri), new XElement(filtered))));
            displayedSeries.Add(new XElement(ClassicChartNamespace + "extLst", new XElement(ClassicChartNamespace + "ext", new XAttribute("uri", ChartFilterExtensionUri),
                new XElement(Chart2013Namespace + "filteredCategoryTitle", new XElement(Chart2013Namespace + "cat",
                    new XElement(ClassicChartNamespace + "strRef", new XElement(ClassicChartNamespace + "f", "'Data'!$A$1")))))));

            byte[] source = PackageEntries.Replace(baseline, chartPath, System.Text.Encoding.UTF8.GetBytes(chart.ToString(SaveOptions.DisableFormatting)), ignoreCase: true);
            return (source, original);
        }

        private static (string Path, XDocument Chart) ReadFilteredChartFixture(byte[] workbook) {
            using var archive = new System.IO.Compression.ZipArchive(new MemoryStream(workbook));
            var entry = Assert.Single(archive.Entries, item => item.FullName.EndsWith("/charts/chart1.xml", StringComparison.Ordinal));
            using Stream xml = entry.Open();
            return (entry.FullName, XDocument.Load(xml));
        }

        [Fact]
        public void RenameWorksheetPersistsRegisteredWorksheetExtensionFormulasAndPreservesVendorMarkup() {
            using var original = ExcelDocument.Create();
            ExcelSheet originalData = original.AddSheet("Data");
            originalData.Cell(1, 1).SetValue(1);
            originalData.Cell(2, 1).SetValue(2);
            ExcelSheet summary = original.AddSheet("Summary");
            summary.AddSparklines("'Data'!A1:A2", "A1");
            const string validationUri = "{CCE6A557-97BC-4B89-ADB6-D9C93CAAB3DF}";
            const string conditionalUri = "{78C0D931-6437-407D-A8EE-F0AAD7539E65}";
            const string vendorValidation = "urn:officeimo:opaque-validation";
            const string vendorConditional = "urn:officeimo:opaque-conditional";
            const string validation = "<x14:dataValidations count='1'><x14:dataValidation type='custom'>"
                + "<x14:formula1><xne:f>Data!$A$1</xne:f></x14:formula1><xne:sqref>B1</xne:sqref>"
                + "</x14:dataValidation></x14:dataValidations>";
            const string conditional = "<x14:conditionalFormattings><x14:conditionalFormatting>"
                + "<x14:cfRule type='expression' priority='1' id='{58DBD98D-459D-418C-A18E-3FFD9A686FCF}'>"
                + "<xne:f>Data!$A$1</xne:f></x14:cfRule>"
                + "<x14:cfRule type='dataBar' priority='2' id='{1B022D5E-DB0C-4BE7-AF09-C5F512751955}'><x14:dataBar>"
                + "<x14:cfvo type='formula'><xne:f>Data!$A$2</xne:f></x14:cfvo><x14:cfvo type='max'/>"
                + "<x14:fillColor rgb='FFFF0000'/></x14:dataBar></x14:cfRule>"
                + "<xne:sqref>C1</xne:sqref></x14:conditionalFormatting></x14:conditionalFormattings>";
            using var document = SdkPackageSnapshot.EditAndLoad(original, package => {
                Sheet summaryEntry = package.WorkbookPart!.Workbook.Sheets!.Elements<Sheet>().Single(entry => entry.Name == "Summary");
                var worksheet = ((WorksheetPart)package.WorkbookPart.GetPartById(summaryEntry.Id!.Value!)).Worksheet;
                var group = Assert.Single(worksheet.Descendants<DocumentFormat.OpenXml.Office2010.Excel.SparklineGroup>());
                group.Formula = new OfficeFormula("'Data'!$A$1:$A$2");
                var extensions = worksheet.GetFirstChild<WorksheetExtensionList>()!;
                AddExtension("{F7C9EE02-42E1-4005-9D12-6889AFFD525C}",
                    "<x15:webExtensions><x15:webExtension appRef='Binding'><xne:f>Data!$A$1</xne:f></x15:webExtension></x15:webExtensions>");
                AddExtension(validationUri, validation);
                AddExtension(vendorValidation, validation);
                AddExtension(conditionalUri, conditional);
                AddExtension(vendorConditional, conditional);
                void AddExtension(string uri, string payload) => extensions.AppendChild(new WorksheetExtension(
                    "<x:ext xmlns:x='http://schemas.openxmlformats.org/spreadsheetml/2006/main' "
                    + "xmlns:x14='http://schemas.microsoft.com/office/spreadsheetml/2009/9/main' "
                    + "xmlns:x15='http://schemas.microsoft.com/office/spreadsheetml/2010/11/main' "
                    + "xmlns:xne='http://schemas.microsoft.com/office/excel/2006/main' uri='" + uri + "'>"
                    + payload + "</x:ext>"));
                worksheet.Save();
            });
            ExcelSheet data = document["Data"];

            data.Name = "Renamed Data";

            using var reopened = SpreadsheetDocument.Open(new MemoryStream(document.ToBytes()), false);
            var saved = Assert.Single(reopened.WorkbookPart!.WorksheetParts,
                part => part.Worksheet.GetFirstChild<WorksheetExtensionList>() != null).Worksheet;
            Assert.Equal("'Renamed Data'!$A$1:$A$2",
                Assert.Single(saved.Descendants<DocumentFormat.OpenXml.Office2010.Excel.SparklineGroup>()).Formula!.Text);
            Assert.Equal("'Renamed Data'!$A$1", Assert.Single(Assert.Single(
                saved.Descendants<DocumentFormat.OpenXml.Office2013.Excel.WebExtension>()).Elements<OfficeFormula>()).Text);
            XNamespace x = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
            XNamespace xne = "http://schemas.microsoft.com/office/excel/2006/main";
            XElement savedExtensions = XDocument.Parse(saved.OuterXml).Root!.Element(x + "extLst")!;
            IEnumerable<string> FormulasUnderExtension(string uri) => Assert.Single(savedExtensions.Elements(x + "ext"),
                ext => (string?)ext.Attribute("uri") == uri).Descendants(xne + "f").Select(formula => formula.Value);
            Assert.Equal(new[] { "'Renamed Data'!$A$1" }, FormulasUnderExtension(validationUri));
            Assert.Equal(new[] { "Data!$A$1" }, FormulasUnderExtension(vendorValidation));
            Assert.Equal(new[] { "'Renamed Data'!$A$1", "'Renamed Data'!$A$2" }, FormulasUnderExtension(conditionalUri));
            Assert.Equal(new[] { "Data!$A$1", "Data!$A$2" }, FormulasUnderExtension(vendorConditional));
        }
    }
}
