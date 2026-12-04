using System.Data;
using System.IO.Compression;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using DocumentFormat.OpenXml.Validation;
using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using OfficeIMO.Tests.TestStreams;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Theory]
        [InlineData("freeze")]
        [InlineData("gridlines")]
        [InlineData("headings")]
        [InlineData("zeros")]
        [InlineData("rightToLeft")]
        [InlineData("zoom")]
        [InlineData("options")]
        [InlineData("selection")]
        public void DeferredWorksheetViewEditsSaveAValidWorkbookViewReference(string edit) {
            using var source = new MemoryStream();
            using (var package = SpreadsheetDocument.Create(source, DocumentFormat.OpenXml.SpreadsheetDocumentType.Workbook)) {
                WorkbookPart workbook = package.AddWorkbookPart();
                WorksheetPart worksheet = workbook.AddNewPart<WorksheetPart>();
                worksheet.Worksheet = new Worksheet(new SheetData());
                workbook.Workbook = new Workbook(new Sheets(new Sheet { Name = "Data", SheetId = 1U, Id = workbook.GetIdOfPart(worksheet) }));
            }

            source.Position = 0;
            using var document = ExcelDocument.Load(source);
            Assert.True(document.IsPackageDeferred);
            ExcelSheet sheet = document["Data"];
            switch (edit) {
                case "freeze": sheet.View.Freeze(1, 1); break;
                case "gridlines": sheet.View.ShowGridlines = false; break;
                case "headings": sheet.View.ShowRowColumnHeadings = false; break;
                case "zeros": sheet.View.ShowZeros = false; break;
                case "rightToLeft": sheet.View.RightToLeft = true; break;
                case "zoom": sheet.View.ZoomScale = 120; break;
                case "options": sheet.ApplyViewOptions(new ExcelWorksheetViewOptions { ZoomScaleNormal = 90 }); break;
                case "selection": sheet.SetWorksheetSelection("B2", new[] { "B2:C3" }); break;
                default: throw new ArgumentOutOfRangeException(nameof(edit));
            }

            using var saved = new MemoryStream();
            document.Save(saved);
            Assert.Empty(document.DeferredPackageOpenings);
            saved.Position = 0;
            using var reopened = SpreadsheetDocument.Open(saved, false);
            Assert.Empty(new OpenXmlValidator().Validate(reopened));
            WorkbookPart reopenedWorkbook = reopened.WorkbookPart!;
            BookViews workbookViews = Assert.IsType<BookViews>(reopenedWorkbook.Workbook.GetFirstChild<BookViews>());
            Assert.Single(workbookViews.Elements<WorkbookView>());
            SheetView savedView = Assert.Single(reopenedWorkbook.WorksheetParts.Single().Worksheet.GetFirstChild<SheetViews>()!.Elements<SheetView>());
            Assert.Equal(0U, savedView.WorkbookViewId!.Value);
        }

        [Fact]
        public void WorksheetViewIgnoresShadowViewsInExtensionsAndUnsupportedAlternatives() {
            string path = Path.Combine(_directoryWithFiles, "WorksheetViewExtensions.xlsx");
            using (var document = ExcelDocument.Create(path)) {
                document.AddSheet("Data").Cell(1, 1).SetValue("A");
                document.Save();
            }

            XNamespace sheet = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
            XNamespace compatibility = "http://schemas.openxmlformats.org/markup-compatibility/2006";
            const string partName = "xl/worksheets/sheet1.xml";
            XElement ShadowView() => new XElement(sheet + "sheetViews",
                new XElement(sheet + "sheetView", new XAttribute("workbookViewId", 0),
                    new XAttribute("showGridLines", 0), new XAttribute("zoomScale", 75),
                    new XElement(sheet + "pane", new XAttribute("state", "frozen"),
                        new XAttribute("xSplit", 2), new XAttribute("ySplit", 3))));
            var extensions = new XElement(sheet + "extLst",
                new XElement(sheet + "ext", new XAttribute("uri", "urn:officeimo:test:shadow-view"), ShadowView()));

            using (var archive = ZipFile.Open(path, ZipArchiveMode.Update)) {
                ZipArchiveEntry part = archive.GetEntry(partName)!;
                XDocument worksheet;
                using (Stream input = part.Open()) worksheet = XDocument.Load(input);
                XElement root = worksheet.Root!;
                root.Elements(sheet + "sheetViews").Remove();
                if (root.Element(sheet + "dimension") == null) {
                    root.AddFirst(new XElement(sheet + "dimension", new XAttribute("ref", "A1")));
                }
                if (root.Element(sheet + "sheetPr") == null) root.AddFirst(new XElement(sheet + "sheetPr"));
                XNamespace future = "urn:officeimo:test:unsupported-view";
                root.SetAttributeValue(XNamespace.Xmlns + "future", future.NamespaceName);
                root.SetAttributeValue(compatibility + "Ignorable", "future");
                root.Element(sheet + "dimension")!.AddBeforeSelf(
                    new XElement(future + "options", new XComment("preserve between sheet properties and dimension")));
                root.Add(new XElement(compatibility + "AlternateContent",
                    new XElement(compatibility + "Choice", new XAttribute("Requires", "future"), ShadowView()),
                    new XElement(compatibility + "Fallback", ShadowView())));
                root.Add(extensions);
                part.Delete();
                using Stream output = archive.CreateEntry(partName).Open();
                worksheet.Save(output);
            }

            var loadOptions = new OfficeIMO.Excel.ExcelLoadOptions { AccessMode = OfficeIMO.DocumentAccessMode.ReadOnly };
            using (var document = ExcelDocument.Load(path, loadOptions)) {
                Assert.True(document.IsPackageDeferred);
                ExcelSheetView view = document["Data"].View;
                ExcelWorksheetViewInfo inspected = view.Inspect();
                Assert.False(inspected.HasPane);
                Assert.True(view.ShowGridlines);
                Assert.Null(view.ZoomScale);
                Assert.Empty(document.DeferredPackageOpenings);
            }

            using (var document = ExcelDocument.Load(path)) {
                Assert.True(document.IsPackageDeferred);
                ExcelSheetView view = document["Data"].View;
                view.ShowGridlines = false;
                view.Freeze(1, 1);
                document.Save();
                Assert.Empty(document.DeferredPackageOpenings);
            }

            using var edited = ZipFile.OpenRead(path);
            using Stream stream = edited.GetEntry(partName)!.Open();
            XElement outputRoot = XDocument.Load(stream).Root!;
            XElement liveView = Assert.Single(outputRoot.Elements(sheet + "sheetViews"));
            XNamespace futureMarkup = "urn:officeimo:test:unsupported-view";
            Assert.Equal(new[] { sheet + "sheetPr", futureMarkup + "options", sheet + "dimension", sheet + "sheetViews" },
                outputRoot.Elements().Take(4).Select(element => element.Name));
            Assert.Equal("preserve between sheet properties and dimension",
                Assert.Single(outputRoot.Element(futureMarkup + "options")!.Nodes().OfType<XComment>()).Value);
            Assert.Equal(2, outputRoot.Element(compatibility + "AlternateContent")!.Elements().Count());
            Assert.Equal("1", (string?)liveView.Element(sheet + "sheetView")?.Element(sheet + "pane")?.Attribute("ySplit"));
            Assert.Equal(sheet + "extLst", outputRoot.Elements().Last().Name);
            XElement writtenExtensions = outputRoot.Element(sheet + "extLst")!;
            Assert.True(XNode.DeepEquals(WithoutNamespaceDeclarations(extensions), WithoutNamespaceDeclarations(writtenExtensions)));

            static XElement WithoutNamespaceDeclarations(XElement element) {
                var copy = new XElement(element);
                foreach (XAttribute declaration in copy.DescendantsAndSelf().Attributes().Where(attribute => attribute.IsNamespaceDeclaration).ToArray()) {
                    declaration.Remove();
                }
                return copy;
            }
        }
        [Fact]
        public void WorksheetObjectsIgnoreMatchingElementsInUnknownExtensions() {
            using var source = new MemoryStream();
            using (var document = ExcelDocument.Create()) {
                document.AddSheet("Data").Cell(1, 1).SetValue(1);
                document.Save(source);
            }

            XNamespace sheet = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
            XNamespace spark = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
            XNamespace formula = "http://schemas.microsoft.com/office/excel/2006/main";
            const string partName = "xl/worksheets/sheet1.xml";
            const string shadowUri = "urn:officeimo:test:worksheet-shadow";
            using (var archive = new ZipArchive(source, ZipArchiveMode.Update, leaveOpen: true)) {
                ZipArchiveEntry part = archive.GetEntry(partName)!;
                XDocument worksheet;
                using (Stream input = part.Open()) worksheet = XDocument.Load(input);
                worksheet.Root!.Add(new XElement(sheet + "extLst",
                    new XElement(sheet + "ext", new XAttribute("uri", shadowUri),
                        new XElement(sheet + "pageSetup", new XAttribute("orientation", "landscape")),
                        new XElement(sheet + "headerFooter", new XElement(sheet + "oddHeader", "&LHidden")),
                        new XElement(spark + "sparklineGroups", new XElement(spark + "sparklineGroup",
                            new XElement(spark + "sparklines", new XElement(spark + "sparkline",
                                new XElement(formula + "f", "Data!A1"),
                                new XElement(formula + "sqref", "D1"))))))));
                part.Delete();
                using Stream output = archive.CreateEntry(partName).Open();
                worksheet.Save(output);
            }

            source.Position = 0;
            using var edited = new MemoryStream();
            using (var document = ExcelDocument.Load(source)) {
                ExcelSheet data = document["Data"];
                Assert.Null(data.PageSetup.Orientation);
                Assert.Empty(data.PageSetup.Header.Left.Text);
                Assert.Empty(data.GetSparklines());

                data.PageSetup.Orientation = OfficePageOrientation.Portrait;
                data.PageSetup.Header.Left.Text = "Visible";
                data.AddSparklines("A1", "D1", ExcelSparklineType.Line);
                Assert.Empty(document.DeferredPackageOpenings);
                document.Save(edited);
            }

            edited.Position = 0;
            using var saved = new ZipArchive(edited, ZipArchiveMode.Read);
            using Stream savedPart = saved.GetEntry(partName)!.Open();
            XElement root = XDocument.Load(savedPart).Root!;
            Assert.Equal("portrait", (string?)root.Element(sheet + "pageSetup")?.Attribute("orientation"));
            Assert.Contains("Visible", (string?)root.Element(sheet + "headerFooter")?.Element(sheet + "oddHeader"));
            XElement last = root.Elements().Last();
            Assert.Equal(sheet + "extLst", last.Name);
            XElement shadow = Assert.Single(last.Elements(), element => (string?)element.Attribute("uri") == shadowUri);
            Assert.Equal("&LHidden", (string?)shadow.Element(sheet + "headerFooter")?.Element(sheet + "oddHeader"));
            Assert.Equal("D1", (string?)Assert.Single(shadow.Descendants(formula + "sqref")));
            Assert.Equal(2, last.Elements(sheet + "ext").Count());
        }

        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void WorksheetZoomKeepsTheFrozenPaneScrollPositionAndSelection(bool openSdk) {
            using var source = new MemoryStream();
            using (var document = ExcelDocument.Create()) {
                document.AddSheet("Data").View.Freeze(1, 0);
                document.Save(source);
            }

            XNamespace sheet = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
            const string partName = "xl/worksheets/sheet1.xml";
            using (var archive = new ZipArchive(source, ZipArchiveMode.Update, leaveOpen: true)) {
                ZipArchiveEntry part = archive.GetEntry(partName)!;
                XDocument markup;
                using (Stream input = part.Open()) markup = XDocument.Load(input);
                XElement view = markup.Root!.Element(sheet + "sheetViews")!.Element(sheet + "sheetView")!;
                XElement pane = view.Element(sheet + "pane")!;
                pane.SetAttributeValue("topLeftCell", "A20");
                pane.AddBeforeSelf(new XComment("before pane"));
                XElement selection = Assert.Single(view.Elements(sheet + "selection"),
                    node => (string?)node.Attribute("pane") == "bottomLeft");
                selection.AddBeforeSelf(new XComment("before selection"));
                selection.SetAttributeValue("activeCell", "B21");
                selection.SetAttributeValue("sqref", "B21:C22");
                part.Delete();
                using Stream output = archive.CreateEntry(partName).Open();
                markup.Save(output);
            }

            source.Position = 0;
            using var saved = new MemoryStream();
            using (var document = ExcelDocument.Load(source)) {
                if (openSdk) _ = document.SdkSnapshot();
                ExcelSheetView view = document["Data"].View;
                view.ZoomScale = 145;
                Assert.Equal("A20", view.Inspect().TopLeftCell);
                document.Save(saved);
            }

            saved.Position = 0;
            XElement editedView = ReadView(saved);
            Assert.Equal(new[] { "before pane", "before selection" },
                editedView.Nodes().OfType<XComment>().Select(node => node.Value));
            Assert.Equal("145", (string?)editedView.Attribute("zoomScale"));
            XElement editedPane = editedView.Element(sheet + "pane")!;
            Assert.Equal("frozen", (string?)editedPane.Attribute("state"));
            Assert.Equal("1", (string?)editedPane.Attribute("ySplit"));
            Assert.Equal("A20", (string?)editedPane.Attribute("topLeftCell"));
            XElement editedSelection = Assert.Single(editedView.Elements(sheet + "selection"),
                node => (string?)node.Attribute("pane") == "bottomLeft");
            Assert.Equal("B21", (string?)editedSelection.Attribute("activeCell"));
            Assert.Equal("B21:C22", (string?)editedSelection.Attribute("sqref"));

            saved.Position = 0;
            using var frozen = new MemoryStream();
            using (var document = ExcelDocument.Load(saved)) {
                document["Data"].View.Freeze(2, 1);
                document.Save(frozen);
            }
            frozen.Position = 0;
            XElement frozenView = ReadView(frozen);
            Assert.Equal(new[] { "before pane", "before selection" },
                frozenView.Nodes().OfType<XComment>().Select(node => node.Value));
            Assert.Equal("2", (string?)frozenView.Element(sheet + "pane")!.Attribute("ySplit"));

            XElement ReadView(Stream package) {
                using var result = new ZipArchive(package, ZipArchiveMode.Read, leaveOpen: true);
                using Stream editedPart = result.GetEntry(partName)!.Open();
                return XDocument.Load(editedPart).Root!.Element(sheet + "sheetViews")!.Element(sheet + "sheetView")!;
            }
        }

        [Fact]
        public void WorksheetViewReadsPendingChangesBeforeDirectSave() {
            using var document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            using var values = new DataTable();
            values.Columns.Add("Name", typeof(string));
            values.Columns.Add("Amount", typeof(int));
            for (int row = 0; row < 100; row++) values.Rows.Add("Item " + row, row);
            sheet.WriteData(values);

            sheet.View.Freeze(2, 1);
            sheet.View.ShowGridlines = false;
            ExcelWorksheetViewInfo pending = sheet.View.Inspect();
            Assert.Equal(2, pending.FrozenRowCount);
            Assert.Equal(1, pending.FrozenColumnCount);
            Assert.False(pending.ShowGridlines);

            using var output = new MemoryStream();
            document.Save(output);
            Assert.Equal(ExcelSavePackageWriter.DirectDataSetPackage, document.LastSaveDiagnostics.Writer);
            output.Position = 0;
            using var reopened = ExcelDocument.Load(output);
            ExcelWorksheetViewInfo persisted = reopened["Data"].View.Inspect();
            Assert.Equal(pending.FrozenRowCount, persisted.FrozenRowCount);
            Assert.Equal(pending.FrozenColumnCount, persisted.FrozenColumnCount);
            Assert.False(persisted.ShowGridlines);
        }

        [Fact]
        public void WorksheetViewEditAndPendingCellSurviveFailedSave() {
            using var source = new MemoryStream();
            using (var document = ExcelDocument.Create()) {
                document.AddSheet("Data").Cell(1, 1).SetValue("Original");
                document.Save(source);
            }

            source.Position = 0;
            using var reopened = ExcelDocument.Load(source);
            ExcelSheet sheet = reopened["Data"];
            sheet.Cell(2, 1).SetValue("Pending");
            sheet.View.Freeze(2, 1);
            using var failed = new ThrowAfterBytesWriteStream(128);
            Assert.Throws<IOException>(() => reopened.Save(failed));

            using var retry = new MemoryStream();
            reopened.Save(retry);
            Assert.Empty(reopened.DeferredPackageOpenings);

            retry.Position = 0;
            using var saved = ExcelDocument.Load(retry);
            ExcelSheet savedSheet = saved["Data"];
            Assert.Equal(2, savedSheet.View.FrozenRows);
            Assert.Equal(1, savedSheet.View.FrozenColumns);
            Assert.Equal("Pending", savedSheet.Cell(2, 1).GetValue<string>());
        }
    }
}
