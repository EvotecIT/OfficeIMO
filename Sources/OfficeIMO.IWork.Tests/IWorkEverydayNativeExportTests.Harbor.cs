using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.IWork;
using A = DocumentFormat.OpenXml.Drawing;
using P = DocumentFormat.OpenXml.Presentation;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace OfficeIMO.IWork.Tests;

public sealed partial class IWorkEverydayNativeExportTests {
    private const string Harbor = "native-exports/harbor-v16/";

    [Fact]
    public void Pages_flowing_table_preserves_all_berths_and_column_widths_across_containers() {
        using var apple = WordprocessingDocument.Open(Corpus(Harbor + "flow.docx"), false);
        string[] expected = ReadRegister(apple);
        Assert.Equal(Enumerable.Range(1, 48).SelectMany(i => new[] { $"Berth {i}", $"Vessel {100 + i}" })
            .Prepend("Harbor register"), expected);
        foreach (var source in Containers("flow.pages")) {
            using var result = source.ConvertToWord(new IWorkConversionOptions {
                Mode = IWorkConversionMode.EditableOnly, KeepPartialEditableContent = true
            });
            Assert.Contains(result.Report.Diagnostics, d => d.Code == "IWORK_PAGES_TABLE_LAYOUT_APPROXIMATED");
            using var saved = new MemoryStream();
            result.Value.Save(saved);
            saved.Position = 0;
            using var actual = WordprocessingDocument.Open(saved, false);
            Assert.Equal(expected, ReadRegister(actual));
        }

        static string[] ReadRegister(WordprocessingDocument document) {
            var body = document.MainDocumentPart!.Document!.Body!;
            var table = Assert.Single(body.Descendants<W.Table>());
            Assert.Equal(new[] { "3600", "3600" }, table.Descendants<W.GridColumn>().Select(c => c.Width!.Value));
            Assert.Empty(table.Descendants<W.VerticalMerge>());
            Assert.Empty(table.Descendants<W.GridSpan>());
            Assert.All(table.Elements<W.TableRow>(), row => Assert.Equal(2, row.Elements<W.TableCell>().Count()));
            return body.Descendants<W.Paragraph>().Select(p => Text(p)).Where(t => t.Length > 0).ToArray();
        }
    }

    [Fact]
    public void Keynote_multiline_boxes_retain_their_centers_and_order_across_containers() {
        using var apple = PresentationDocument.Open(Corpus(Harbor + "harbor.pptx"), false);
        var expected = Frames(apple);
        Assert.Equal(new[] { "Harbor 1|Dock schedule", "Harbor 2|Dock schedule|Evening shift" },
            expected.Select(frame => frame.Text));
        foreach (var source in Containers("harbor.key")) {
            using var result = source.ConvertToPowerPoint();
            result.Report.RequireCompleteEditableReconstruction();
            Assert.Contains(result.Report.Diagnostics, d => d.Code == "IWORK_KEYNOTE_AUTO_HEIGHT_APPROXIMATED");
            using var saved = new MemoryStream();
            result.Value.Save(saved);
            saved.Position = 0;
            using var actual = PresentationDocument.Open(saved, false);
            var frames = Frames(actual);
            Assert.Equal(expected.Select(f => f.Text), frames.Select(f => f.Text));
            foreach (var (reference, frame) in expected.Zip(frames)) {
                Assert.Equal(reference.Left, frame.Left);
                Assert.Equal(reference.Width, frame.Width);
                Assert.InRange(Math.Abs(reference.Center - frame.Center), 0L, 2L);
                Assert.InRange(Math.Abs(reference.Height - frame.Height), 0L, 9L * 12700);
            }
        }

        static (string Text, long Left, long Width, long Center, long Height)[] Frames(PresentationDocument document) {
            var presentation = document.PresentationPart!;
            return presentation.Presentation!.SlideIdList!.Elements<P.SlideId>().Select(id => {
                var slide = (SlidePart)presentation.GetPartById(id.RelationshipId!);
                var shape = Assert.Single(slide.Slide!.Descendants<P.Shape>(), s => !string.IsNullOrWhiteSpace(s.TextBody?.InnerText));
                var transform = shape.ShapeProperties!.GetFirstChild<A.Transform2D>()!;
                long height = transform.Extents!.Cy!.Value;
                return (string.Join("|", shape.TextBody!.Descendants<A.Text>().Select(t => t.Text)),
                    transform.Offset!.X!.Value, transform.Extents.Cx!.Value, transform.Offset.Y!.Value + height / 2, height);
            }).ToArray();
        }
    }

    [Fact]
    public void Numbers_currency_products_and_total_retain_expressions_and_numeric_caches_across_containers() {
        using var apple = SpreadsheetDocument.Open(Corpus(Harbor + "charges.xlsx"), false);
        var expected = ReadCharges(apple, 1, "zł");
        foreach (var source in Containers("charges.numbers")) {
            using var result = source.ConvertToExcel();
            result.Report.RequireCompleteEditableReconstruction();
            Assert.Contains(result.Report.Diagnostics, d => d.Code == "IWORK_NUMBERS_CURRENCY_DISPLAY_APPROXIMATED");
            using var saved = new MemoryStream();
            result.Value.Save(saved);
            saved.Position = 0;
            using var actual = SpreadsheetDocument.Open(saved, false);
            Assert.Equal(expected, ReadCharges(actual, 0, "PLN"));
        }

        static (string Address, string Kind, string? Value)[] ReadCharges(SpreadsheetDocument document, int title, string currency) {
            var workbook = document.WorkbookPart!;
            var sheet = Assert.Single(workbook.WorksheetParts).Worksheet!;
            var cells = sheet.Descendants<Cell>().ToArray();
            Assert.Equal(title == 1 ? new[] { "A1:C1" } : Array.Empty<string>(),
                sheet.Descendants<MergeCell>().Select(m => m.Reference!.Value));
            var formulas = cells.Where(c => c.CellFormula != null).ToArray();
            int first = 2 + title;
            Assert.Equal(new[] { $"C{first}", $"C{first + 1}", $"C{first + 2}" },
                formulas.Select(c => c.CellReference!.Value));
            Assert.Equal(new[] { $"A{first}*B{first}", $"A{first + 1}*B{first + 1}", $"SUM(C{first}:C{first + 1})" },
                formulas.Select(c => c.CellFormula!.Text));
            Assert.Equal(new[] { "5", "15", "20" }, formulas.Select(c => c.CellValue!.Text));
            var styles = workbook.WorkbookStylesPart!.Stylesheet!;
            foreach (var cell in formulas) {
                Assert.Equal("number", Value(workbook, cell).kind);
                var style = styles.CellFormats!.Elements<CellFormat>().ElementAt((int)cell.StyleIndex!.Value);
                var format = styles.NumberingFormats!.Elements<NumberingFormat>().Single(f => f.NumberFormatId!.Value == style.NumberFormatId!.Value);
                Assert.Contains(currency, format.FormatCode!.Value);
            }
            return cells.Where(c => c.CellValue != null || c.InlineString != null).Select(c => {
                string address = c.CellReference!.Value!;
                int row = int.Parse(address.Substring(1), System.Globalization.CultureInfo.InvariantCulture) - title;
                var content = Value(workbook, c);
                return (Address: $"{address[0]}{row}", Kind: content.kind, Value: content.value);
            }).Where(c => c.Address != "A0").ToArray();
        }
    }

    private static IEnumerable<IWorkSourceDocument> Containers(string file) {
        VerifyManifest("harbor-v16/" + Path.GetFileNameWithoutExtension(file) + ".json");
        string path = Corpus(Harbor + file);
        var original = IWorkSourceDocument.Load(path);
        Assert.Equal(IWorkContainerKind.ZipPackage, original.ContainerKind);
        yield return original;
        string root = Directory.CreateTempSubdirectory().FullName;
        try {
            string package = Path.Combine(root, file);
            ZipFile.ExtractToDirectory(path, package);
            var directory = IWorkSourceDocument.Load(package);
            Assert.Equal(IWorkContainerKind.DirectoryBundle, directory.ContainerKind);
            yield return directory;
            string index = Path.Combine(package, "Index");
            ZipFile.CreateFromDirectory(index, Path.Combine(package, "Index.zip"));
            Directory.Delete(index, recursive: true);
            string nested = Path.Combine(root, "nested-" + file);
            ZipFile.CreateFromDirectory(package, nested);
            var source = IWorkSourceDocument.Load(nested);
            Assert.Equal(IWorkContainerKind.ZipPackageWithNestedIndex, source.ContainerKind);
            yield return source;
        } finally {
            Directory.Delete(root, recursive: true);
        }
    }
}
