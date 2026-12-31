using System.IO.Compression;
using System.Text.RegularExpressions;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        private const string MainNamespaceOfOldFormulas = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

        /// <summary>
        /// A calculated formula is saved as Excel saves it: a plain element, marked to be calculated again only when it calls
        /// a volatile function, beside a result of its own type.
        /// </summary>
        [Fact]
        public void CalculatedFormulasAreSavedAsPlainElementsAndOnlyVolatileOnesAreMarked() {
            using MemoryStream saved = CreateCalculatedFormulas();
            string xml = ReadFirstSheet(saved);

            Assert.DoesNotContain("x:f", xml);
            Assert.Equal(new[] { "TODAY()", "SUM(OFFSET(A1,0,0,2,1))" },
                Regex.Matches(xml, "<f ca=\"1\">([^<]*)</f>").Cast<Match>().Select(match => match.Groups[1].Value));
            Assert.DoesNotContain("ca=\"0\"", xml);
            Assert.Matches("<c r=\"B1\"[^>]*><f>A1\\*2</f><v>4</v>", xml);
            Assert.Matches("<c r=\"B2\" t=\"str\"><f>\"TODAY\\(\\)\"&amp;A2</f><v>TODAY\\(\\)3</v>", xml);
            Assert.Matches("<c r=\"B3\" t=\"b\"><f>A1&gt;1</f><v>1</v>", xml);
            Assert.Matches("<c r=\"B4\" t=\"e\"><f>A1/0</f><v>#DIV/0!</v>", xml);
        }

        [Fact]
        public void ACalculatedVolatileFormulaIsNotReportedAsStaleUntilTheSheetIsInvalidated() {
            using ExcelDocument document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).Formula("TODAY()");
            document.Calculate();
            Assert.False(Assert.Single(sheet.GetFormulaCells()).IsDirty);

            sheet.InvalidateFormulas();
            Assert.True(Assert.Single(sheet.GetFormulaCells()).IsDirty);
        }

        /// <summary>
        /// Versions up to 4.1 saved a calculated formula under a prefix it declared itself. Such a workbook gives the same
        /// worksheet as one with plain formulas, whichever way an edit is saved.
        /// </summary>
        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void FormulasSavedUnderTheirOwnPrefixReadAsPlainOnes(bool throughModel) {
            const string rows = "<row r=\"1\"><c r=\"A1\"><v>2</v></c><c r=\"B1\"><f>A1*2</f><v>4</v></c><c r=\"C1\"><f t=\"shared\" ref=\"C1:C2\" si=\"0\">A1+1</f><v>3</v></c>"
                + "<c r=\"D1\"><f ca=\"1\">RAND()</f><v>0.5</v></c></row>"
                + "<row r=\"2\"><c r=\"A2\"><v>3</v></c><c r=\"B2\" t=\"str\"><f>\"a &amp; \"&amp;A2</f><v>a &amp; 3</v></c><c r=\"C2\"><f t=\"shared\" si=\"0\" /><v>4</v></c>"
                + "<c r=\"D2\"><f t=\"array\" ref=\"D2:D3\">A1:A2*2</f><v>4</v></c></row>"
                + "<row r=\"3\"><c r=\"B3\" t=\"b\"><f>A1&gt;1</f><v>1</v></c><c r=\"C3\" t=\"e\"><f>A1/0</f><v>#DIV/0!</v></c><c r=\"D3\"><v>6</v></c></row>";
            string old = Regex.Replace(rows, "<f( ca=\"1\")?([^>]*?)( /)?>", match => "<x:f" + match.Groups[2].Value
                + (match.Groups[1].Success ? " ca=\"1\"" : " ca=\"0\"") + " xmlns:x=\"" + MainNamespaceOfOldFormulas + "\"" + match.Groups[3].Value + ">")
                .Replace("</f>", "</x:f>");

            Assert.Equal(EditAndSave(rows), EditAndSave(old));

            string EditAndSave(string data) {
                using MemoryStream workbook = ReplaceFirstSheet(CreateCalculatedFormulas(),
                    xml => Regex.Replace(xml, "<sheetData>.*</sheetData>", ("<sheetData>" + data + "</sheetData>").Replace("$", "$$")));
                using var saved = new MemoryStream();
                using (ExcelDocument document = ExcelDocument.Load(workbook)) {
                    if (throughModel) document[0].InsertRows(1, 1);
                    else document[0].Cell(5, 1).Value(7D);
                    document.Save(saved);
                }
                string xml = ReadFirstSheet(saved);
                // A cell the edit leaves alone is copied as the earlier version wrote it.
                return throughModel ? xml : xml.Replace("x:f", "f").Replace(" xmlns:x=\"" + MainNamespaceOfOldFormulas + "\"", string.Empty).Replace(" ca=\"0\"", string.Empty);
            }
        }

        /// <summary>A save that merges cell changes into a worksheet corrects the extension ids it copies, and so does one that needs the model.</summary>
        [Theory]
        [InlineData(false)]
        [InlineData(true)]
        public void SavingAChangedWorksheetCorrectsTheExtensionIdsBehindItsRows(bool needsModel) {
            const string id = "{78C0D931-6437-407d-A8EE-F0AAD7539E65}";
            using MemoryStream workbook = ReplaceFirstSheet(CreateCalculatedFormulas(), xml => {
                // An edited row out of column order is left to the model.
                if (needsModel) xml = Regex.Replace(xml, "(<c r=\"A2\".*?</c>)(<c r=\"B2\".*?</c>)", "$2$1");
                return xml.Replace("</worksheet>", "<extLst><ext uri=\"" + id.ToUpperInvariant() + "\"/><ext uri=\"{OTHER}\"/></extLst></worksheet>");
            });
            using var saved = new MemoryStream();
            using (ExcelDocument document = ExcelDocument.Load(workbook)) {
                document[0].Cell(2, 1).Value(9D);
                document.Save(saved);
                Assert.Equal(!needsModel, document.IsPackageDeferred);
            }
            string xml = ReadFirstSheet(saved);
            Assert.Contains("uri=\"" + id + "\"", xml);
            Assert.Contains("uri=\"{OTHER}\"", xml);
            Assert.DoesNotContain(id.ToUpperInvariant(), xml);
        }

        private static MemoryStream CreateCalculatedFormulas() {
            var saved = new MemoryStream();
            using ExcelDocument document = ExcelDocument.Create();
            ExcelSheet sheet = document.AddSheet("Data");
            sheet.Cell(1, 1).Value(2D);
            sheet.Cell(2, 1).Value(3D);
            string[] formulas = { "A1*2", "\"TODAY()\"&A2", "A1>1", "A1/0", "TODAY()", "SUM(OFFSET(A1,0,0,2,1))" };
            for (int index = 0; index < formulas.Length; index++) sheet.Cell(index + 1, 2).Formula(formulas[index]);
            document.Calculate();
            document.Save(saved);
            return saved;
        }

        private static string ReadFirstSheet(MemoryStream workbook) {
            using var package = new ZipArchive(new MemoryStream(workbook.ToArray()), ZipArchiveMode.Read);
            using var reader = new StreamReader(package.GetEntry("xl/worksheets/sheet1.xml")!.Open());
            return reader.ReadToEnd();
        }

        private static MemoryStream ReplaceFirstSheet(MemoryStream workbook, Func<string, string> replace) {
            string xml = replace(ReadFirstSheet(workbook));
            using (var package = new ZipArchive(workbook, ZipArchiveMode.Update, leaveOpen: true)) {
                package.GetEntry("xl/worksheets/sheet1.xml")!.Delete();
                using var writer = new StreamWriter(package.CreateEntry("xl/worksheets/sheet1.xml").Open());
                writer.Write(xml);
            }
            workbook.Position = 0;
            return workbook;
        }
    }
}
